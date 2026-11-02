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

namespace SWOT_MFG
{
    public partial class FrmSupplierPaymentAdvise : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        //string FlagG = "SP";              
        DataTable dt1 = new DataTable();
        DataTable dt2 = new DataTable();
        DataTable dt3 = new DataTable();
        DataTable dt4 = new DataTable();
        DataTable dt = new DataTable();
        int _intIncNo;


        public FrmSupplierPaymentAdvise()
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
                    //DeleteTable();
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
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtData2 = new DataTable();
                DataTable DtData3 = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                DataTable DtAllocate2 = new DataTable();
                DataTable DtAllocate3 = new DataTable();


                string com = txtEntryNo.Text + '/' + txtAccYear.Text;

                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("InvoiceDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("Particulars", typeof(string)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
                for (int i = 0; i < GrdPending.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["EntryNo"] = Convert.ToString(com);
                    DRow["InvoiceNo"] = Convert.ToString(GrdPending.Rows[i].Cells[0].Value);
                    DRow["InvoiceDate"] = Convert.ToDateTime(GrdPending.Rows[i].Cells[1].Value).ToString("dd/MM/yyyy");
                    DRow["Particulars"] = Convert.ToString(GrdPending.Rows[i].Cells[2].Value);
                    DRow["Amount"] = Convert.ToString(GrdPending.Rows[i].Cells[3].Value);
                    DRow["VoucherNo"] = Convert.ToString(GrdPending.Rows[i].Cells[4].Value);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("InvoiceDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Particulars", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                for (int i = 0; i < GrdInvoice.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["EntryNo"] = Convert.ToString(com);
                    DRow1["InvoiceNo"] = Convert.ToString(GrdInvoice.Rows[i].Cells[0].Value);
                    DRow1["InvoiceDate"] = Convert.ToDateTime(GrdInvoice.Rows[i].Cells[1].Value).ToString("dd/MM/yyyy");
                    DRow1["Particulars"] = Convert.ToString(GrdInvoice.Rows[i].Cells[2].Value);
                    DRow1["Amount"] = Convert.ToString(GrdInvoice.Rows[i].Cells[3].Value);
                    DRow1["SINO"] = Convert.ToInt32(i + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                DataRow DRow2 = null;
                DtData2.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("InvoiceNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("InvoiceDate", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Particulars", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                for (int i = 0; i < GrdDeduction.RowCount - 1; i++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["EntryNo"] = Convert.ToString(com);
                    DRow2["InvoiceNo"] = Convert.ToString(GrdDeduction.Rows[i].Cells[0].Value);
                    DRow2["InvoiceDate"] = Convert.ToDateTime(GrdDeduction.Rows[i].Cells[1].Value).ToString("dd/MM/yyyy");
                    DRow2["Particulars"] = Convert.ToString(GrdDeduction.Rows[i].Cells[2].Value);
                    DRow2["Amount"] = Convert.ToString(GrdDeduction.Rows[i].Cells[3].Value);
                    DRow2["SINO"] = Convert.ToInt32(i + 1);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }

                DataRow DRow3 = null;
                DtData3.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("PaymentType", typeof(string)));
                DtData3.Columns.Add(new DataColumn("CheqeNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("CheqeDate", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BankDetails", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));
                for (int i = 0; i < GrdPayMent.RowCount - 1; i++)
                {
                    DRow3 = DtData3.NewRow();

                    DRow3["EntryNo"] = Convert.ToString(com);
                    DRow3["PaymentType"] = Convert.ToString(GrdPayMent.Rows[i].Cells[0].Value);
                    DRow3["CheqeNo"] = Convert.ToString(GrdPayMent.Rows[i].Cells[1].Value);
                    DRow3["CheqeDate"] = Convert.ToString(GrdPayMent.Rows[i].Cells[2].Value);
                    DRow3["BankDetails"] = Convert.ToString(GrdPayMent.Rows[i].Cells[3].Value);
                    DRow3["Amount"] = Convert.ToString(GrdPayMent.Rows[i].Cells[4].Value);
                    DRow3["SINO"] = Convert.ToInt32(i + 1);
                    DtData3.Rows.Add(DRow3);
                    DtAllocate3 = DtData3;
                }


                dt = BL.SupplierPaymentAdvise(txtEntryNo.Text + '/' + txtAccYear.Text, txtEntryDt.Text, txtAccYear.Text, txtEntryNo.Text, txtSupplierCode.Text, txtSupplier.Text, TxtPurchase.Text, TxtPurValue.Text, TxtworkDescription.Text,
                   SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                     DtAllocate, DtAllocate1, DtAllocate2, DtAllocate3, FlagType);


                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);

                    GrdPending.Rows.Clear();
                    GrdInvoice.Rows.Clear();
                    GrdPayMent.Rows.Clear();
                    GrdDeduction.Rows.Clear();
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    //FillGrid();
                    //AutoDepartmentCode();
                    CodeGen();
                    txtSupplier.Focus();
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
                if (SW.ValidateForm(this))
                {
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
                int aa = sf.GetFileLineNumber();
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
                    SW.SWCntrlsClear(this);
                    GrdInvoice.Rows.Clear();
                    GrdPayMent.Rows.Clear();
                    GrdPending.Rows.Clear();
                    GrdDeduction.Rows.Clear();
                    StrAction = "Save";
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
                switch (_strOpt)
                {

                    case "Supplier":
                        SW.SWComSearch("select DISTINCT PartyCode, PartyName ,BillNo,BillDate,BalAmt from viwBillDetails ", "Supplier", "PartyCode", "PartyName", this, "", "Supplier Code", "Supplier Name", "Asc", "BillNo", "Invoice No", "BillDate", "Invoice Date", "BalAmt", "Balance Amount", "", "", "", "", "", 0, "");
                        break;

                    case "InnerSupplier":
                        SW.SWComSearch("Select EntryNo,EntryDt, SupplierCode,SupplierName From Tbl_SupplierPaymentAdviseHd WHERE AccountYear='" + MdlAuto.StrAccYear + "' ", "InnerSupplier", "EntryNo", "EntryDt", this, "where", "Entry No", "Entry Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Invoice":
                        SW.SWComSearch("select distinct BillNo,BillDate,BalAmt from viwBillDetails  WHERE PartyCode ='" + txtSupplierCode.Text + "'", "Invoice", "BillNo", "BillDate", this, "where", "Bill No", "Bill Date", "Asc", "BalAmt", "Amount", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Supplier":

                        txtSupplierCode.Text = FrmView.listvar;
                        txtSupplier.Text = FrmView.ListSubVar;
                        GrdPending.Rows.Clear();

                        dt = BL.SelectSupplierPaymentAdvise(txtSupplierCode.Text, "PendBills", "");
                        int RowCnt = 0;
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i <= dt.Rows.Count - 1; i++)
                            {
                                GrdPending.Rows.Add();
                                GrdPending.Rows[RowCnt].Cells[0].Value = dt.Rows[i][0].ToString();
                                GrdPending.Rows[RowCnt].Cells[1].Value = Convert.ToDateTime(dt.Rows[i][1].ToString()).ToString("dd/MM/yyyy");

                                GrdPending.Rows[RowCnt].Cells[2].Value = "";
                                GrdPending.Rows[RowCnt].Cells[3].Value = dt.Rows[i][2].ToString();
                                GrdPending.Rows[RowCnt].Cells[4].Value = dt.Rows[i][3].ToString();
                                RowCnt = RowCnt + 1;
                            }

                        }

                        int RowCount = 0;
                        break;

                    case "InnerSupplier":
                        TxtSSupplier.Text = FrmView.listvar;
                        TxtSSuppli.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        break;
                    case "Invoice":
                        int RowCount1 = GrdInvoice.RowCount;
                        if ((GrdInvoice.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            if (SW.SWGridCheckReapted(GrdInvoice, FrmView.listvar, 0))
                            {
                                RowCount1 = GrdInvoice.RowCount;
                                GrdInvoice.Rows.Add();
                                GrdInvoice.Rows[RowCount1 - 1].Cells[0].Value = FrmView.listvar;
                                GrdInvoice.Rows[RowCount1 - 1].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdInvoice.Rows[RowCount1 - 1].Cells[3].Value = FrmView.ListSubVar1;
                                GrdInvoice.Rows[RowCount1 - 1].Cells[2].Selected = true;
                                GrdInvoice.CurrentCell = GrdInvoice.Rows[RowCount1 - 1].Cells[2];

                            }
                            else
                            {
                                MessageBox.Show("Invoice No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdInvoice, FrmView.listvar, 0))
                            {
                                RowCount = GrdInvoice.RowCount;
                                GrdInvoice.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdInvoice.CurrentRow.Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdInvoice.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                GrdInvoice.CurrentRow.Cells[2].Selected = true;
                                GrdInvoice.CurrentCell = GrdInvoice.CurrentRow.Cells[2];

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



        private void GrdSDebitNote_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSDebitNote.CurrentCell.ColumnIndex == 7)
                    {
                        FrmSupplierPaymentAdvise_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string Credit = Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value);
                        string[] SP;
                        SP = Credit.Split("/".ToCharArray());
                        txtEntryNo.Text = SP[0];
                        txtAccYear.Text = SP[1];
                        DisplayHeaderTable(Credit, "SelectHd");
                        DisplayDtTable(Credit, "SelectDt");
                        DisplayAccountDtTable(Credit, "SelectAccountDt");
                        DisplayAccountDtTable1(Credit, "SelectAccountDt1");
                        DisplayAccountDtTable2(Credit, "SelectAccountDt2");
                        TbCtrlDebitNote.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSDebitNote.CurrentCell.ColumnIndex == 8)
                    {
                        FrmSupplierPaymentAdvise_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectSupplierPaymentAdvise(Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value), "Delete", "");
                            // DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSDebitNote.CurrentRow.Cells[0].Value), "GDN", "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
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

        private void CodeGen()
        {
            try
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_SupplierPaymentAdviseHd", "IncNo", "", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                txtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                txtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String EntryNo, String Type)
        {
            try
            {
                dt = BL.SelectSupplierPaymentAdvise(EntryNo, "SelectHd", "");
                if (dt.Rows.Count > 0)
                {

                    txtEntryDt.Text = Convert.ToDateTime(dt.Rows[0]["EntryDt"]).ToString("dd/MM/yyyy");

                    txtSupplierCode.Text = dt.Rows[0]["SupplierCode"].ToString();
                    txtSupplier.Text = dt.Rows[0]["SupplierName"].ToString();
                    TxtPurchase.Text = dt.Rows[0]["PurchaseOrderRef"].ToString();
                    TxtPurValue.Text = dt.Rows[0]["PurchaseOrderValue"].ToString();
                    TxtworkDescription.Text = dt.Rows[0]["WorkDescription"].ToString();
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


        public void DisplayDtTable(String EntryNo, String Type)
        {
            try
            {
                GrdPending.Rows.Clear();
                dt1 = BL.SelectSupplierPaymentAdvise(EntryNo, "SelectDt", "");
                int row = 0;
                if (dt1.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt1.Rows.Count - 1; i++)
                    {
                        GrdPending.Rows.Add();
                        GrdPending.Rows[row].Cells[0].Value = dt1.Rows[i]["InvoiceNo"];
                        GrdPending.Rows[row].Cells[1].Value = Convert.ToDateTime(dt1.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdPending.Rows[row].Cells[2].Value = dt1.Rows[i]["Particulars"];
                        GrdPending.Rows[row].Cells[3].Value = dt1.Rows[i]["Amount"];
                        row += 1;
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
        public void DisplayAccountDtTable(String EntryNo, String Type)
        {
            try
            {
                GrdInvoice.Rows.Clear();
                dt2 = BL.SelectSupplierPaymentAdvise(EntryNo, "SelectAccountDt", "");
                int row = 0;
                if (dt2.Rows.Count > 0)
                {

                    for (int i = 0; i <= dt2.Rows.Count - 1; i++)
                    {
                        GrdInvoice.Rows.Add();
                        GrdInvoice.Rows[row].Cells[0].Value = dt2.Rows[i]["InvoiceNo"];
                        GrdInvoice.Rows[row].Cells[1].Value = Convert.ToDateTime(dt2.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdInvoice.Rows[row].Cells[2].Value = dt2.Rows[i]["Particulars"];
                        GrdInvoice.Rows[row].Cells[3].Value = dt2.Rows[i]["Amount"];
                        row += 1;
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
        public void DisplayAccountDtTable1(String EntryNo, String Type)
        {
            try
            {
                GrdDeduction.Rows.Clear();
                dt3 = BL.SelectSupplierPaymentAdvise(EntryNo, "SelectAccountDt1", "");
                int row = 0;
                if (dt3.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt3.Rows.Count - 1; i++)
                    {
                        GrdDeduction.Rows.Add();
                        GrdDeduction.Rows[row].Cells[0].Value = dt3.Rows[i]["InvoiceNo"];
                        GrdDeduction.Rows[row].Cells[1].Value = Convert.ToDateTime(dt3.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdDeduction.Rows[row].Cells[2].Value = dt3.Rows[i]["Particulars"];
                        GrdDeduction.Rows[row].Cells[3].Value = dt3.Rows[i]["Amount"];
                        row += 1;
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


        public void DisplayAccountDtTable2(String EntryNo, String Type)
        {
            try
            {
                GrdPayMent.Rows.Clear();
                dt4 = BL.SelectSupplierPaymentAdvise(EntryNo, "SelectAccountDt2", "");
                int row = 0;
                if (dt4.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt4.Rows.Count - 1; i++)
                    {
                        GrdPayMent.Rows.Add();
                        GrdPayMent.Rows[row].Cells[0].Value = dt4.Rows[i]["PaymentType"];
                        GrdPayMent.Rows[row].Cells[1].Value = dt4.Rows[i]["CheqeNo"];
                        GrdPayMent.Rows[row].Cells[2].Value = Convert.ToDateTime(dt4.Rows[i]["CheqeDate"]).ToString("dd/MM/yyyy");
                        GrdPayMent.Rows[row].Cells[3].Value = dt4.Rows[i]["BankDetails"];
                        GrdPayMent.Rows[row].Cells[4].Value = dt4.Rows[i]["Amount"];

                        row += 1;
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
                GrdSDebitNote.Rows.Clear();
                dt = BL.SelectSupplierPaymentAdvise("", "FillGrid", MdlAuto.StrAccYear);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSDebitNote.Rows.Add();
                        GrdSDebitNote.Rows[i].Cells[0].Value = dt.Rows[i]["EntryNo"].ToString();
                        GrdSDebitNote.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["EntryDt"].ToString()).ToString("dd/MM/yyyy");
                        GrdSDebitNote.Rows[i].Cells[2].Value = dt.Rows[i]["SupplierCode"].ToString();
                        GrdSDebitNote.Rows[i].Cells[3].Value = dt.Rows[i]["SupplierName"].ToString();
                        GrdSDebitNote.Rows[i].Cells[4].Value = dt.Rows[i]["PurchaseOrderRef"].ToString();
                        GrdSDebitNote.Rows[i].Cells[5].Value = dt.Rows[i]["PurchaseOrderValue"].ToString();
                        GrdSDebitNote.Rows[i].Cells[6].Value = dt.Rows[i]["WorkDescription"].ToString();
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

        private void TbCtrlDebitNote_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlDebitNote.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdPending.Rows.Clear();
                    GrdInvoice.Rows.Clear();
                    GrdDeduction.Rows.Clear();
                    GrdPayMent.Rows.Clear();
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        SW.SWCntrlsClear(this);
                        CodeGen();
                        GrdPending.Rows.Clear();
                        GrdPayMent.Rows.Clear();
                        GrdDeduction.Rows.Clear();
                        GrdInvoice.Rows.Clear();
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

                TxtSSupplier.Clear();
                TxtSSuppli.Clear();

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

        private void TxtSDebitNoteNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InnerSupplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPay");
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

        private void TxtSDebitNoteNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InnerSupplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPay");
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

        private void TxtSDebitNoteNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSSupplier.Text != "")
                {
                    dt = BL.SelectSupplierPaymentAdvise(TxtSSupplier.Text, "TextChanged", "");
                    GrdSDebitNote.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSDebitNote.Rows.Add();
                            GrdSDebitNote.Rows[i].Cells[0].Value = dt.Rows[i]["EntryNo"].ToString();
                            GrdSDebitNote.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["EntryDt"].ToString()).ToString("dd/MM/yyyy");
                            GrdSDebitNote.Rows[i].Cells[2].Value = dt.Rows[i]["SupplierCode"].ToString();
                            GrdSDebitNote.Rows[i].Cells[3].Value = dt.Rows[i]["SupplierName"].ToString();
                            GrdSDebitNote.Rows[i].Cells[4].Value = dt.Rows[i]["PurchaseOrderRef"].ToString();
                            GrdSDebitNote.Rows[i].Cells[5].Value = dt.Rows[i]["PurchaseOrderValue"].ToString();
                            GrdSDebitNote.Rows[i].Cells[6].Value = dt.Rows[i]["WorkDescription"].ToString();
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

        private void TxtSDebitNoteNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSSupplier, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDebitNoteNo_Leave(object sender, EventArgs e)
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

        private void TxtTotalAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtPurValue.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSDebitNote_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSDebitNote);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSDebitNote_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSDebitNote);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtSDebitNoteNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("InnerSupplier");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPay");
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

        private void LblDebitNoteDate_Click(object sender, EventArgs e)
        {

        }

        private void FrmSupplierPaymentAdvise_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmSupplierPaymentAdvise_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSDebitNote);
                SW.SWGridColor(GrdInvoice);
                SW.SWGridColor(GrdDeduction);
                SW.SWGridColor(GrdPayMent);
                SW.SWGridColor(GrdPending);
                SW.SWRowHeaderNo(GrdSDebitNote);
                SW.SWRowHeaderNo(GrdInvoice);
                SW.SWRowHeaderNo(GrdPending);
                SW.SWRowHeaderNo(GrdPayMent);
                SW.SWRowHeaderNo(GrdDeduction);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSupplierPaymentAdvise_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmSupplierPaymentAdvise_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Supplier Payment Advise", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Supplier Payment Advise", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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


        private void GrdPending_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdPending);
        }

        private void GrdPending_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPending, 1, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdPending);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdPending.Rows.Insert(GrdPending.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdPending);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPending_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void GrdPending_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (txtSupplierCode.Text != "" || txtSupplier.Text != "" || txtSupplierCode.Text == "" || txtSupplier.Text == "")
                {
                    if (Convert.ToString(GrdPending.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdPending.CurrentRow.Cells[0].Value) == null)
                    {
                        GrdPending.CurrentRow.Cells[0].ReadOnly = true;
                        GrdPending.CurrentRow.Cells[1].ReadOnly = true;
                        GrdPending.CurrentRow.Cells[2].ReadOnly = true;
                        GrdPending.CurrentRow.Cells[3].ReadOnly = true;

                    }
                    else
                    {
                        GrdPending.CurrentRow.Cells[0].ReadOnly = true;
                        GrdPending.CurrentRow.Cells[1].ReadOnly = true;
                        GrdPending.CurrentRow.Cells[2].ReadOnly = false;
                        GrdPending.CurrentRow.Cells[3].ReadOnly = true;

                    }
                }
                if (GrdPending.RowCount > 1)
                {
                    LblAccDeleteF2.Visible = true;
                    LblRowInsert.Visible = true;
                }
                else
                {
                    LblAccDeleteF2.Visible = false;
                    LblRowInsert.Visible = false;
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

        private void txtSupplierCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtSupplierCode_Enter(object sender, EventArgs e)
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

        private void txtSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPay");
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

        private void txtSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPay");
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

        private void txtSupplierCode_Leave(object sender, EventArgs e)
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

        private void txtSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPay");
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

        private void GrdInvoice_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (txtSupplierCode.Text != "" || txtSupplier.Text != "" || txtSupplierCode.Text == "" || txtSupplier.Text == "")
                {
                    if (Convert.ToString(GrdInvoice.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdInvoice.CurrentRow.Cells[0].Value) == null)
                    {
                        LblGrdAccF1Help.Visible = true;
                        GrdInvoice.CurrentRow.Cells[0].ReadOnly = true;
                        GrdInvoice.CurrentRow.Cells[1].ReadOnly = true;
                        GrdInvoice.CurrentRow.Cells[2].ReadOnly = true;
                        GrdInvoice.CurrentRow.Cells[3].ReadOnly = true;

                    }
                    else
                    {
                        GrdInvoice.CurrentRow.Cells[0].ReadOnly = true;
                        GrdInvoice.CurrentRow.Cells[1].ReadOnly = true;
                        GrdInvoice.CurrentRow.Cells[2].ReadOnly = false;
                        GrdInvoice.CurrentRow.Cells[3].ReadOnly = true;

                    }
                    if (GrdInvoice.RowCount > 1)
                    {
                        LblAccDeleteF2.Visible = true;
                        LblRowInsert.Visible = true;
                    }
                    else
                    {
                        LblAccDeleteF2.Visible = false;
                        LblRowInsert.Visible = false;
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
        private void GrdInvoice_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdInvoice.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPay");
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

        private void GrdInvoice_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (GrdInvoice.CurrentCell.ColumnIndex == 0)
                {
                    int keyCode = (int)Keys.F1;
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWGridLastColRowGen(GrdInvoice, 0, 13);
                    }
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (GrdInvoice.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("Invoice");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPay");
                            FrmV.ShowDialog(this);
                        }
                    }

                }
                if (e.KeyCode == Keys.Enter)
                {
                    SW.SWGridLastColRowGen(GrdInvoice, 1, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdInvoice);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdInvoice.Rows.Insert(GrdInvoice.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdInvoice);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInvoice_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdInvoice);

        }

        private void GrdInvoice_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInvoice_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdInvoice.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Invoice");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SupplierPay");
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

        private void txtSupplier_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdDeduction_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdDeduction);
        }

        private void GrdPayMent_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdPayMent);
        }

        private void GrdPayMent_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (txtSupplierCode.Text == "" || txtSupplier.Text == "")
                {
                    LblGrdAccF1Help.Visible = true;
                    GrdPayMent.CurrentRow.Cells[0].ReadOnly = true;
                    GrdPayMent.CurrentRow.Cells[1].ReadOnly = true;
                    GrdPayMent.CurrentRow.Cells[2].ReadOnly = true;
                    GrdPayMent.CurrentRow.Cells[3].ReadOnly = true;
                    GrdPayMent.CurrentRow.Cells[4].ReadOnly = true;
                }
                else
                {
                    GrdPayMent.CurrentRow.Cells[0].ReadOnly = false;
                    GrdPayMent.CurrentRow.Cells[1].ReadOnly = false;
                    GrdPayMent.CurrentRow.Cells[2].ReadOnly = false;
                    GrdPayMent.CurrentRow.Cells[3].ReadOnly = false;
                    GrdPayMent.CurrentRow.Cells[4].ReadOnly = false;
                }
                if (GrdPayMent.RowCount > 1)
                {
                    label8.Visible = true;
                    label9.Visible = true;
                }
                else
                {
                    label8.Visible = false;
                    label9.Visible = false;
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


        private void GrdDeduction_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdDeduction, 1, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdDeduction);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdDeduction.Rows.Insert(GrdDeduction.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdDeduction);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPayMent_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPayMent, 1, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdPayMent);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdPayMent.Rows.Insert(GrdPayMent.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdPayMent);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (txtSupplierCode.Text == "" || txtSupplier.Text == "")
                {
                    //if (Convert.ToString(GrdDeduction.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdDeduction.CurrentRow.Cells[0].Value) == null)
                    //{
                    GrdDeduction.CurrentRow.Cells[0].ReadOnly = true;
                    GrdDeduction.CurrentRow.Cells[1].ReadOnly = true;
                    GrdDeduction.CurrentRow.Cells[2].ReadOnly = true;
                    GrdDeduction.CurrentRow.Cells[3].ReadOnly = true;
                }
                else
                {
                    GrdDeduction.CurrentRow.Cells[0].ReadOnly = false;
                    GrdDeduction.CurrentRow.Cells[1].ReadOnly = false;
                    GrdDeduction.CurrentRow.Cells[2].ReadOnly = false;
                    GrdDeduction.CurrentRow.Cells[3].ReadOnly = false;
                }
                if (GrdDeduction.RowCount > 1)
                {
                    label11.Visible = true;
                    label10.Visible = true;
                }
                else
                {
                    label11.Visible = false;
                    label10.Visible = false;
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
        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtEntryDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");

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