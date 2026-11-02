using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmSystemJV : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        int _intIncNo;
        string FlagG = "GJ";
        //string FlagByTo;

        public FrmSystemJV()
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
                    InsertSysJV(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    InsertSysJV(StrFlagtype);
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

        private void InsertSysJV(String Type)
        {
            try
            {
                DataTable dt = new DataTable();
                DataTable dtdata3 = new DataTable();
                DataTable dtAllocate = new DataTable();
                if (Type == "Insert")
                {
                    CodeGen();
                }
                string com =TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                dtdata3.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                dtdata3.Columns.Add(new DataColumn("ByTo", typeof(string)));
                dtdata3.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                dtdata3.Columns.Add(new DataColumn("AccountName", typeof(string)));
                dtdata3.Columns.Add(new DataColumn("Debit", typeof(string)));
                dtdata3.Columns.Add(new DataColumn("Credit", typeof(string)));
                dtdata3.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DataRow DRow3 = null;
                for (int i = 0; i < GrdAccount.RowCount - 1; i++)
                {
                    DRow3 = dtdata3.NewRow();
                    DRow3["VoucherNo"] = Convert.ToString(com);
                    DRow3["ByTo"] = Convert.ToString(GrdAccount.Rows[i].Cells[0].Value);
                    DRow3["AccountCode"] = Convert.ToString(GrdAccount.Rows[i].Cells[1].Value);
                    DRow3["AccountName"] = Convert.ToString(GrdAccount.Rows[i].Cells[2].Value);
                    DRow3["Debit"] = Convert.ToString(GrdAccount.Rows[i].Cells[3].Value);
                    DRow3["Credit"] = Convert.ToString(GrdAccount.Rows[i].Cells[4].Value);
                    DRow3["SlNo"] = Convert.ToInt32(i + 1);
                    dtdata3.Rows.Add(DRow3);

                }
                dtAllocate = dtdata3;
                String Cancel = "";
                if (ChkCancel.Checked == true)
                {
                    Cancel = "1";
                }
                else
                {
                    Cancel = "0";
                }
                if (TxtPFEmployeer.Text == "") TxtPFEmployeer.Text = "0.00";

                dt = BL.InsertSystemJV(com.ToString(), Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, TxtVoucherNo.Text.ToString().Substring(0, 5), CmbMonth.Text,
                    Convert.ToInt32(TxtYear.Text), TxtEmpCatogery.Text, TxtProjectSalary.Text, TxtHDFCBank.Text,
                    TxtByCheque.Text, TxtSBIBank.Text, TxtSalaryHold.Text, TxtPFEmployee.Text,
                    (TxtOTWages.Text), TxtPFEmployeer.Text, TxtStaffLoan.Text, TxtTDS.Text,
                   TxtLOP.Text, TxtProfessionalTax.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("MM/dd/yyyy"),
                    Type, txtCodeGen.Text, FlagG, dtAllocate, Cancel, TxtCancelReason.Text,txtESI.Text ,txtSecurityDeposit.Text,TxtLocationCode.Text);

                DataTable dti = new DataTable();
                dti = BL.SelectGACTransaction(com.ToString(), FlagG, "Delete");
                // sql = "DELETE FROM Tbl_GAcTransaction WHERE VoucherNo='" + com.ToString() + "' AND FlagG='GJ'";

                string DebitAccount = "";
                string CreditAccount = "";

                string DebitAccountName = "";
                string CreditAccountName = "";

                string strnarration = "for month" + CmbMonth.Text + " year " + Convert.ToString(TxtYear.Text);
                if (ChkCancel.Checked == false)
                {
                    for (int i = 0; i <= GrdAccount.Rows.Count - 2; i++)
                    {
                        string ByTo = GrdAccount.Rows[i].Cells[0].Value.ToString();
                        string AccCode = GrdAccount.Rows[i].Cells[1].Value.ToString();
                        string Debit = GrdAccount.Rows[i].Cells[3].Value.ToString();
                        string Credit = GrdAccount.Rows[i].Cells[4].Value.ToString();


                        // For taking the DebitEntry
                        for (int j = 0; j <= GrdAccount.RowCount - 2; j++)
                        {
                            if (DebitAccount == "")
                            {
                                if (Convert.ToString(GrdAccount.Rows[j].Cells[0].Value) == "BY")
                                {
                                    DebitAccount = GrdAccount.Rows[j].Cells[1].Value.ToString();
                                    DebitAccountName = GrdAccount.Rows[j].Cells[2].Value.ToString();
                                }
                            }

                        }
                        for (int j = 0; j <= GrdAccount.RowCount - 2; j++)
                        {
                            if (CreditAccount == "")
                            {
                                if (Convert.ToString(GrdAccount.Rows[j].Cells[0].Value) == "TO")
                                {
                                    CreditAccount = "A00050"; //GrdAccount.Rows[j].Cells[1].Value.ToString();
                                    CreditAccountName = "SALARY PAYABLE";
                                }
                            }

                        }
                        if (ByTo == "BY")
                        {
                            dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Debit, CreditAccountName, "", strnarration, "GJ", "TO", TxtAccountYear.Text, "", TxtVoucherDate.Text, "", "", "", "", "", "");
                            // sql = "Insert into Tbl_GAcTransaction(VoucherNo,DbEntry,CrEntry,VoucherDate,Amount,Narration,FlagG,FlagBYTo,AccYear,VoucherDateT) values ('" + com.ToString() + "','" + AccCode + "','','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "'," + Convert.ToDouble(Debit) + ",'" + CreditAccountName + " " + strnarration + "','GJ','TO','" + TxtAccountYear.Text + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "')";
                        }
                        if (ByTo == "TO")
                        {
                            dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Credit, DebitAccountName, "", strnarration, "GJ", "TO", TxtAccountYear.Text, "", TxtVoucherDate.Text, "", "", "", "", "", "");
                            //sql = "Insert into Tbl_GAcTransaction(VoucherNo,DbEntry,CrEntry,VoucherDate,Amount,Narration,FlagG,FlagBYTo,AccYear,VoucherDateT) values ('" + com.ToString() + "','','" + AccCode + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "'," + Convert.ToDouble(Credit) + ",'" + DebitAccountName+" "+strnarration + "','GJ','TO','" + TxtAccountYear.Text + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "')";
                        }
                    }

                }
                else
                {
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GJ", "Delete");
                }

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    string No = txtCodeGen.Text + TxtVoucherNo.Text;
                    GrdAccount.Rows.Clear();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    SW.SWCntrlsClear(this);
                    TxtPFEmployeer.Text = "0.00";
                    DTP5.Enabled = true;
                    CmbMonth.SelectedIndex = -1;
                   
                    if (MessageBox.Show("Do you want to Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        SW.PrintRpt("SystemJV.rpt", "Tbl_SystemJV", "VoucherNo", No);
                    }
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                  
                  
                    CodeGen();
                    SW.SetFunctionalrights("Accounts", "Payroll System JV");
                    StrAction = "Save";
                 
                    SW.SWFormButtonStatus(this, "Save");
                    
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

        private void Caltot()
        {
            Double CR = 0;
            Double DR = 0;
            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {

                DR = DR + Convert.ToDouble(GrdAccount.Rows[i].Cells[3].Value);
                CR = CR+ Convert.ToDouble(GrdAccount.Rows[i].Cells[4].Value);             

            }
            txtDebitTotal.Text = DR.ToString();
            txtCreditTotal.Text = CR.ToString();
            txtDiffrence.Text = (DR - CR).ToString();
        }
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (!string.IsNullOrEmpty(txtDiffrence.Text))
                {
                    if (Convert.ToDouble(txtDiffrence.Text) != 0)
                    {
                        //MessageBox.Show("Credit Debit Should not Match", CompanyName);
                        //return;
                    }
                }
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Payroll System JV");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdAccount.Rows.Clear();

                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    DTP5.Enabled = true;
                    ShowCurrentMonthYear();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    CmbMonth.SelectedIndex = -1;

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
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName,StateName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "ASC", "StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "VoucherNo":
                        SW.SWComSearch("select distinct VoucherNo,VoucherDate from Tbl_SystemJV", "VoucherNo", "VoucherNo", "VoucherDate", this, "", "Voucher No", "Voucher Date", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                   
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "VoucherNo":
                        TxtSPurchaseOrderNo.Text = FrmView.listvar;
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

        private void TxtSLoanRequestNo_DoubleClick(object sender, EventArgs e)
        {

        }

        private void FrmSystemJV_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Payroll System JV");
                SW.SWFormColor(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                SW.SWGridColor(GrdAccount);
                SW.SWGridColor(GrdEditSupplierPO);
                SW.SWRowHeaderNo(GrdAccount);
                SW.SWRowHeaderNo(GrdEditSupplierPO);

                ShowCurrentMonthYear();
                TxtEmpCatogery.Text = "Employee";
                DTP5.Enabled = true;
                TxtPFEmployeer.Text = "0.00";
                CmbMonth.Focus();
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

        private void TpSystemJV_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpSystemJV.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                        DTP5.Enabled = true;
                        GrdAccount.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        CmbMonth.SelectedIndex = -1;
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                    }
                    BtnSubmit.Text = "&Submit";
                }
                else if (TpSystemJV.SelectedTab.Text == "Edit")
                {
                    SW.SetFunctionalrights("Accounts", "Payroll System JV");
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SetFunctionalrights("Accounts", "Payroll System JV");
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        GrdAccount.Rows.Clear();
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        CmbMonth.SelectedIndex = -1;
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();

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
                //GrdEditSupplierPO.Rows.Clear();
                DataTable DtFill = new DataTable();
                DtFill = BL.SelectSystemJV("", "", MdlAuto.StrAccYear, "", "FillGrid");
                if (DtFill.Rows.Count > 0)
                {
                    //for (int i = 0; i < DtFill.Rows.Count; i++)
                    //{
                    //    GrdEditSupplierPO.Rows.Add();
                    //    GrdEditSupplierPO.Rows[i].Cells[0].Value = DtFill.Rows[i]["VoucherNo"].ToString();
                    //    GrdEditSupplierPO.Rows[i].Cells[1].Value = DtFill.Rows[i]["VoucherDate"].ToString();
                    //    GrdEditSupplierPO.Rows[i].Cells[2].Value = DtFill.Rows[i]["Month"].ToString();
                    //    GrdEditSupplierPO.Rows[i].Cells[3].Value = DtFill.Rows[i]["Year"].ToString();
                    //    GrdEditSupplierPO.Rows[i].Cells[4].Value = DtFill.Rows[i]["LocationCode"].ToString();

                    //}
                    GrdEditSupplierPO.AutoGenerateColumns = false;
                    GrdEditSupplierPO.DataSource = DtFill;
                }
                else
                {
                    GrdEditSupplierPO.AutoGenerateColumns = false;
                    GrdEditSupplierPO.DataSource = DtFill;
                    GrdEditSupplierPO.Refresh();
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
        private void FillGrid1()
        {
            try
            {
               
                DataTable DtFill = new DataTable();
                DtFill = BL.SelectSystemJV("", "", MdlAuto.StrAccYear, "", "FillGrid1");
                if (DtFill.Rows.Count > 0)
                {
                    GrdEditSupplierPO.AutoGenerateColumns = false;
                    GrdEditSupplierPO.DataSource = DtFill;
                }
                else
                {
                    GrdEditSupplierPO.AutoGenerateColumns = false;
                    GrdEditSupplierPO.DataSource = DtFill;
                    GrdEditSupplierPO.Refresh();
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
        private void FrmSystemJV_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Payroll System JV");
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




        private void FrmSystemJV_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtYear_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if ((CmbMonth.Text != "" && TxtYear.Text.Length == 4)  &&(BtnSubmit.Text!="&Update"))
                {
                    SqlConnection con;
                    SqlCommand cmd;
                    SqlDataReader dr;
                    string qry = null;
                    String varType = "";

                    con = SW.SwotConnection();
                    con.Open();
                    qry = "select DATEADD(M,1,'" + TxtYear.Text + "/" + CmbMonth.Text + "/01')-1";
                    cmd = new SqlCommand(qry, con);
                    dr = cmd.ExecuteReader();
                    if (dr.Read())
                    {
                        varType = dr[0].ToString();
                    }
                    dr.Close();
                    con.Close();
                    TxtVoucherDate.Text = Convert.ToDateTime(varType).ToString("dd/MM/yyyy");
                    codegenew();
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
                if (TxtLocationCode.Text != "")
                {
                    FlagG = "GJ";
                    TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtVoucherDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                        txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                        string strmaxdate = "";
                        strmaxdate = SW.SWGetMaxDate("Tbl_BankPaymentHt", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
                        if (strmaxdate.ToString() != "")
                            TxtVoucherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                    }
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                }
                //FlagG = "GJ";
                //txtCodeGen.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyMMdd");
                //_intIncNo = SW.SWGetMaxCode1("viwJournalIncNo", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"));
                //TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                //TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
           
        }
        private void codegenew()
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    FlagG = "GJ";
                    TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtVoucherDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                        txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                        string strmaxdate = "";
                        strmaxdate = SW.SWGetMaxDate("Tbl_BankPaymentHt", "VoucherDate", "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
                        if (strmaxdate.ToString() != "")
                            TxtVoucherDate.Text = Convert.ToDateTime(strmaxdate.ToString()).ToString("dd/MM/yyyy");
                    }
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_BankPaymentHt", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    }
                    TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                }
                //FlagG = "GJ";
                //txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMMdd");
                //_intIncNo = SW.SWGetMaxCode1("viwJournalIncNo", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"));
                //TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                //TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }
        private void ShowCurrentMonthYear()
        {
            try
            {
                String sMonth = DateTime.Now.ToString("MM");
                String sYear = DateTime.Now.Year.ToString();
                TxtYear.Text = sYear;
                switch (sMonth)
                {
                    case "01":
                        CmbMonth.SelectedIndex = 0;
                        break;
                    case "02":
                        CmbMonth.SelectedIndex = 1;
                        break;
                    case "03":
                        CmbMonth.SelectedIndex = 2;
                        break;
                    case "04":
                        CmbMonth.SelectedIndex = 3;
                        break;
                    case "05":
                        CmbMonth.SelectedIndex = 4;
                        break;
                    case "06":
                        CmbMonth.SelectedIndex = 5;
                        break;
                    case "07":
                        CmbMonth.SelectedIndex = 6;
                        break;
                    case "08":
                        CmbMonth.SelectedIndex = 7;
                        break;
                    case "09":
                        CmbMonth.SelectedIndex = 8;
                        break;
                    case "10":
                        CmbMonth.SelectedIndex = 9;
                        break;
                    case "11":
                        CmbMonth.SelectedIndex = 10;
                        break;
                    case "12":
                        CmbMonth.SelectedIndex = 11;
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
        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtVoucherDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
                codegenew();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private string ChkBYTO()
        {
            string functionReturnValue = null;
            int ByTotal = 0;
            int ToTotal = 0;
            int i = 0;
            ByTotal = 0;
            ToTotal = 0;
            for (i = 0; i <= GrdAccount.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdAccount.Rows[i].Cells[0].Value) == "BY")
                {
                    ByTotal = ByTotal + 1;
                }
                else if (Convert.ToString(GrdAccount.Rows[i].Cells[0].Value) == "TO")
                {
                    ToTotal = ToTotal + 1;
                }
            }
            if (Convert.ToDouble(ByTotal) > Convert.ToDouble(ToTotal))
            {
                functionReturnValue = "BY";
            }
            else if (Convert.ToDouble(ToTotal) > Convert.ToDouble(ByTotal))
            {
                functionReturnValue = "TO";
            }
            else if (Convert.ToDouble(ToTotal) == Convert.ToDouble(ByTotal))
            {
                functionReturnValue = "EQU";
            }
            return functionReturnValue;

        }
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                string com = txtCodeGen.Text + TxtVoucherNo.Text;
                DataTable SelectDtDataNEW = new DataTable();
                int intCount = 0;
                SelectDtDataNEW = BL.SelectSystemJV(com.ToString(), CmbMonth.Text, TxtYear.Text, TxtEmpCatogery.Text, "CheckMonth");
                if (SelectDtDataNEW.Rows.Count > 0)
                {
                    intCount = Convert.ToInt32(SelectDtDataNEW.Rows[0]["cnt"].ToString());
                }
                if (intCount > 0)
                {
                    MessageBox.Show("Already Exist for this Month & year", SW.strCompanyName);

                }


                if ((BtnSubmit.Text == "&Submit") && (intCount == 0))
                {
                    TxtPFEmployeer.Text = "0.00";
                    DataTable SelectDtData = new DataTable();
                   SelectDtData = BL.SelectSystemJV(com.ToString(), CmbMonth.Text, TxtYear.Text, TxtEmpCatogery.Text, "PayRollData");

                    ////DataTable SelectDtData1 = new DataTable();
                    ////SelectDtData1 = BL.SelectSystemJV(com.ToString(), CmbMonth.Text, TxtYear.Text, TxtEmpCatogery.Text, "PayRollData1");

                    ////DataTable SelectDtData2 = new DataTable();
                    ////SelectDtData2 = BL.SelectSystemJV(com.ToString(), CmbMonth.Text, TxtYear.Text, TxtEmpCatogery.Text, "PayRollData2");
                    ////double renumerationamt1=0.0;
                    ////double renumerationamt2=0.0;
                    ////if (!string.IsNullOrEmpty(SelectDtData1.Rows[0]["ProjectSalary"].ToString()))
                    ////{
                    ////    renumerationamt1 = Convert.ToDouble(SelectDtData1.Rows[0]["ProjectSalary"].ToString());
                    ////    renumerationamt2 = Convert.ToDouble(SelectDtData2.Rows[0]["ProjectSalary"].ToString());
                    ////}
                   double debittotal;
                   double credittotal;
                   debittotal = 0;
                   credittotal = 0;
                    dt = BL.SelectSystemJV("", CmbMonth.Text, TxtYear.Text, "", "BtnProcess");
                    // string qry = "select CAST(Round(SUM(Amount),0) As numeric(18,2)),PMonth,PYear from ViwEPFAccount Where Percentage!='12%' and PMonth='" + CmbMonth.Text + "' And PYear='" + TxtYear.Text + "' Group By PMonth,PYear";
                    if (dt.Rows.Count > 0)
                    {
                        GrdAccount.Rows.Clear();
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdAccount.Rows.Add();
                            GrdAccount.Rows[i].Cells[0].Value = dt.Rows[i]["BYTO"].ToString();
                            GrdAccount.Rows[i].Cells[1].Value = dt.Rows[i]["Ledgercode"].ToString();
                            GrdAccount.Rows[i].Cells[2].Value = dt.Rows[i]["LedgerName"].ToString();
                            GrdAccount.Rows[i].Cells[3].Value = dt.Rows[i]["Debit"].ToString();
                            GrdAccount.Rows[i].Cells[4].Value = dt.Rows[i]["Credit"].ToString();
                            debittotal = debittotal + Convert.ToDouble(dt.Rows[i]["Debit"].ToString());
                            credittotal = credittotal + Convert.ToDouble(dt.Rows[i]["Credit"].ToString());
                           
                        }
                        txtDebitTotal.Text = debittotal.ToString();
                        txtCreditTotal.Text = credittotal.ToString();
                        txtDiffrence.Text = (debittotal - credittotal).ToString();
                    }

                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(SelectDtData.Rows[0]["ProjectSalary"])))
                        {
                           // TxtProjectSalary.Text = (Convert.ToDouble(SelectDtData.Rows[0]["ProjectSalary"].ToString()) - (renumerationamt1 + renumerationamt2)).ToString();
                            //txtRenumeration1.Text = renumerationamt1.ToString();
                            //txtRenumeration2.Text = renumerationamt2.ToString();
                            TxtPFEmployee.Text = SelectDtData.Rows[0]["PF"].ToString();
                            TxtOTWages.Text = SelectDtData.Rows[0]["OTWages"].ToString();
                            TxtStaffLoan.Text = SelectDtData.Rows[0]["Loan"].ToString();
                            TxtTDS.Text = SelectDtData.Rows[0]["Incometax"].ToString();
                            TxtLOP.Text = SelectDtData.Rows[0]["LOP"].ToString();
                            TxtProfessionalTax.Text = SelectDtData.Rows[0]["ProfessionalTax"].ToString();
                            txtNetAmount.Text = SelectDtData.Rows[0]["NetAmount"].ToString();
                            txtESI.Text = SelectDtData.Rows[0]["ESIDed"].ToString();
                            if (TxtPFEmployeer.Text == "") TxtPFEmployeer.Text = "0.00";

                            GrdAccount.Rows.Clear();
                            //for (int i = 0; i < 11; i++)
                            //{
                            //    GrdAccount.Rows.Add();
                            //}

                            //GrdAccount.Rows[0].Cells[0].Value = "BY";
                            //GrdAccount.Rows[0].Cells[1].Value = "A00074";
                            //GrdAccount.Rows[0].Cells[2].Value = "PROJECT SALARY";
                            //GrdAccount.Rows[0].Cells[3].Value = (Convert.ToDouble(SelectDtData.Rows[0]["ProjectSalary"].ToString()) - (renumerationamt1 + renumerationamt2));
                            //GrdAccount.Rows[0].Cells[4].Value = "0.00";

                            //GrdAccount.Rows[1].Cells[0].Value = "BY";
                            //GrdAccount.Rows[1].Cells[1].Value = "A00080";
                            //GrdAccount.Rows[1].Cells[2].Value = "WAGES OT";
                            //GrdAccount.Rows[1].Cells[3].Value = SelectDtData.Rows[0]["OTWages"].ToString();
                            //GrdAccount.Rows[1].Cells[4].Value = "0.00";

                            //GrdAccount.Rows[2].Cells[0].Value = "BY";
                            //GrdAccount.Rows[2].Cells[1].Value = "A00084";
                            //GrdAccount.Rows[2].Cells[2].Value = "REMUNERATION TO A.DURAISAMY";
                            //GrdAccount.Rows[2].Cells[3].Value = renumerationamt1;
                            //GrdAccount.Rows[2].Cells[4].Value = "0.00";

                            //GrdAccount.Rows[3].Cells[0].Value = "BY";
                            //GrdAccount.Rows[3].Cells[1].Value = "A00085";
                            //GrdAccount.Rows[3].Cells[2].Value = "REMUNERATION TO D.VIJAYALAKSHMI";
                            //GrdAccount.Rows[3].Cells[3].Value = renumerationamt2;
                            //GrdAccount.Rows[3].Cells[4].Value = "0.00";

                            //debittotal = (Convert.ToDouble(SelectDtData.Rows[0]["ProjectSalary"].ToString())) - (renumerationamt1 + renumerationamt2) + Convert.ToDouble(SelectDtData.Rows[0]["OTWages"].ToString()) + Convert.ToDouble(renumerationamt1 + renumerationamt2);

                            //GrdAccount.Rows[4].Cells[0].Value = "TO";
                            //GrdAccount.Rows[4].Cells[1].Value = "A00219";
                            //GrdAccount.Rows[4].Cells[2].Value = "EMPLOYEE EPF CONTRIBUTION @12%";
                            //GrdAccount.Rows[4].Cells[3].Value = "0.00";
                            //GrdAccount.Rows[4].Cells[4].Value = (Convert.ToDouble(SelectDtData.Rows[0]["PF"].ToString())).ToString();


                            ////GrdAccount.Rows.Add();
                            //GrdAccount.Rows[5].Cells[0].Value = "TO";
                            //GrdAccount.Rows[5].Cells[1].Value = "A00220";
                            //GrdAccount.Rows[5].Cells[2].Value = "PROFESSIONAL TAX";
                            //GrdAccount.Rows[5].Cells[3].Value = "0.00";
                            //GrdAccount.Rows[5].Cells[4].Value = SelectDtData.Rows[0]["ProfessionalTax"].ToString();
                            //// GrdAccount.Rows.Add();
                            //GrdAccount.Rows[6].Cells[0].Value = "TO";
                            //GrdAccount.Rows[6].Cells[1].Value = "A00225";
                            //GrdAccount.Rows[6].Cells[2].Value = "TDS PAYABLE ON SALARY";
                            //GrdAccount.Rows[6].Cells[3].Value = "0.00";
                            //GrdAccount.Rows[6].Cells[4].Value = SelectDtData.Rows[0]["Incometax"].ToString();

                            //// GrdAccount.Rows.Add();
                            //GrdAccount.Rows[7].Cells[0].Value = "TO";
                            //GrdAccount.Rows[7].Cells[1].Value = "A00210";
                            //GrdAccount.Rows[7].Cells[2].Value = "STAFF LOAN";
                            //GrdAccount.Rows[7].Cells[3].Value = "0.00";
                            //GrdAccount.Rows[7].Cells[4].Value = SelectDtData.Rows[0]["Loan"].ToString();

                            //GrdAccount.Rows[8].Cells[0].Value = "TO";
                            //GrdAccount.Rows[8].Cells[1].Value = "A00226";
                            //GrdAccount.Rows[8].Cells[2].Value = "LOSS OF PAY";
                            //GrdAccount.Rows[8].Cells[3].Value = "0.00";
                            //GrdAccount.Rows[8].Cells[4].Value = SelectDtData.Rows[0]["LOP"].ToString();

                            //GrdAccount.Rows[9].Cells[0].Value = "TO";
                            //GrdAccount.Rows[9].Cells[1].Value = "A00310";
                            //GrdAccount.Rows[9].Cells[2].Value = "OTHER DEDUCTION";
                            //GrdAccount.Rows[9].Cells[3].Value = "0.00";
                            //GrdAccount.Rows[9].Cells[4].Value = SelectDtData.Rows[0]["OtherDeduction"].ToString();


                            //// GrdAccount.Rows.Add();
                            //GrdAccount.Rows[10].Cells[0].Value = "TO";
                            //GrdAccount.Rows[10].Cells[1].Value = "A00050";
                            //GrdAccount.Rows[10].Cells[2].Value = "SALARY PAYABLE";
                            //GrdAccount.Rows[10].Cells[3].Value = "0.00";
                            //GrdAccount.Rows[10].Cells[4].Value = SelectDtData.Rows[0]["NetAmount"].ToString();
                            ////Convert.ToDouble(SelectDtData.Rows[0]["LOP"].ToString()) +
                            //credittotal = Convert.ToDouble(SelectDtData.Rows[0]["LOP"].ToString()) + Convert.ToDouble(SelectDtData.Rows[0]["OtherDeduction"].ToString()) + Convert.ToDouble(SelectDtData.Rows[0]["PF"].ToString()) + Convert.ToDouble(SelectDtData.Rows[0]["ProfessionalTax"].ToString()) + Convert.ToDouble(SelectDtData.Rows[0]["Incometax"].ToString()) + Convert.ToDouble(SelectDtData.Rows[0]["Loan"].ToString()) + Convert.ToDouble(SelectDtData.Rows[0]["NetAmount"].ToString());

                            //txtDebitTotal.Text = debittotal.ToString();
                            //txtCreditTotal.Text = credittotal.ToString();
                            //txtDiffrence.Text = (debittotal - credittotal).ToString();
                            TxtByCheque.Text = "0.00";
                            TxtSalaryHold.Text = "0.00";
                            TxtHDFCBank.Text = "0.00";
                            TxtSBIBank.Text = "0.00";
                            TxtEmpCatogery.Text = "";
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

        public void DisplayHtTable(String Month, String Year, String EmployeeCatogery, String Type)
        {
            try
            {
                DataTable SelectDtData = new DataTable();
                string Cash = Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[0].Value);
                TxtVoucherDate.Text = Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[1].Value);
                SelectDtData = BL.SelectSystemJV(Cash, Month, Year, "", Type);
                if (SelectDtData.Rows.Count > 0)
                {

                    TxtLocationCode.Text = SelectDtData.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtVoucherNo.Text = Cash.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                    txtCodeGen.Text = SelectDtData.Rows[0]["Codegen"].ToString();
                    CmbMonth.Text = SelectDtData.Rows[0]["Month"].ToString();
                    TxtYear.Text = SelectDtData.Rows[0]["Year"].ToString();
                    TxtEmpCatogery.Text = SelectDtData.Rows[0]["EmployeeCatogery"].ToString();
                    TxtProjectSalary.Text = SelectDtData.Rows[0]["ProjectSalary"].ToString();
                    TxtHDFCBank.Text = SelectDtData.Rows[0]["HDFCBank"].ToString();
                    TxtByCheque.Text = SelectDtData.Rows[0]["ByCheque"].ToString();
                    TxtSBIBank.Text = SelectDtData.Rows[0]["SBIBank"].ToString();
                    TxtSalaryHold.Text = SelectDtData.Rows[0]["SalaryHold"].ToString();
                    TxtPFEmployee.Text = SelectDtData.Rows[0]["PFEmployee"].ToString();
                    TxtOTWages.Text = SelectDtData.Rows[0]["OTWages"].ToString();
                    TxtPFEmployeer.Text = SelectDtData.Rows[0]["PFEmployeer"].ToString();
                    TxtStaffLoan.Text = SelectDtData.Rows[0]["StaffLoan"].ToString();
                    TxtTDS.Text = SelectDtData.Rows[0]["TDS"].ToString();
                    TxtLOP.Text = SelectDtData.Rows[0]["LOP"].ToString();
                    TxtProfessionalTax.Text = SelectDtData.Rows[0]["ProfessionalTax"].ToString();
                    TxtAccountYear.Text = SelectDtData.Rows[0]["AccountYear"].ToString();
                    TxtLocationCode.Text = SelectDtData.Rows[0]["LocationCode"].ToString();
                    txtSecurityDeposit.Text = SelectDtData.Rows[0]["SecurityDeposit"].ToString();
                    txtESI.Text = SelectDtData.Rows[0]["ESI"].ToString();

                    if (SelectDtData.Rows[0]["Cancel"].ToString() == "1")
                    {
                        ChkCancel.Checked = true;
                    }
                    else
                    {
                        ChkCancel.Checked = false;
                    }
                    TxtCancelReason.Text = SelectDtData.Rows[0]["CancelReason"].ToString();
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
        public void DisplayAccountDetails(String Type4, String VoucheNo,string Month,string Year)
        {
            try
            {
                dt = BL.SelectSystemJV(VoucheNo, Month, Year, TxtEmpCatogery.Text, "SelectAccount");
                double debittotal = 0;
                double credittotal = 0;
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
                        debittotal = debittotal + Convert.ToDouble(dt.Rows[i]["Debit"].ToString());
                        credittotal = credittotal + Convert.ToDouble(dt.Rows[i]["Credit"].ToString());
                        //if (dt.Rows[0]["AccountCode"].ToString() == "A00084")
                        //{
                        //    txtRenumeration1.Text = dt.Rows[0]["Debit"].ToString();
                        //}
                        //if (dt.Rows[0]["AccountCode"].ToString() == "A00085")
                        //{
                        //    txtRenumeration2.Text = dt.Rows[0]["Debit"].ToString();
                        //}
                        //if (dt.Rows[0]["AccountCode"].ToString() == "A00050")
                        //{
                        //    txtNetAmount.Text = dt.Rows[0]["Credit"].ToString();
                        //}
                    }
                    txtDebitTotal.Text = debittotal.ToString();
                    txtCreditTotal.Text = credittotal.ToString();
                    txtDiffrence.Text = (debittotal - credittotal).ToString();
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
        private void GrdEditSupplierPO_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdEditSupplierPO.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Accounts", "Payroll System JV");
                        //FrmSystemJV_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP5.Enabled = false;
                       
                        CmbMonth.Text = Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[2].Value);
                        TxtYear.Text = Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[3].Value);
                        DisplayHtTable("","","", "SelectHt");
                        DisplayAccountDetails("SelectAccount", Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[0].Value), CmbMonth.Text, TxtYear.Text);
                        TpSystemJV.SelectedTab = Add;
                        TxtVoucherNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdEditSupplierPO.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Accounts", "Payroll System JV");
                        //FrmSystemJV_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");

                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            String EmpCat = SW.SWGet_Name("EmployeeCatogery", "Tbl_SystemJV", "VoucherNo", Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[0].Value));
                            DeleteDtData = BL.SelectSystemJV(Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[0].Value), Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[2].Value), Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[3].Value), EmpCat, "Delete");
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

        private void FrmSystemJV_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Payroll Journal Voucher", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Payroll Journal Voucher", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if ((CmbMonth.Text != "" && TxtYear.Text.Length == 4) &&(BtnSubmit.Text!="&Update"))
                {
                    SqlConnection con;
                    SqlCommand cmd;
                    SqlDataReader dr;
                    string qry = null;
                    String varType = "";

                    con = SW.SwotConnection();
                    con.Open();
                    qry = "select DATEADD(M,1,'"+TxtYear.Text+"/"+CmbMonth.Text+"/01')-1";
                    cmd = new SqlCommand(qry, con);
                    dr = cmd.ExecuteReader();
                    if (dr.Read())
                    {
                        varType = dr[0].ToString();
                    }
                    dr.Close();
                    con.Close();
                    TxtVoucherDate.Text = Convert.ToDateTime(varType).ToString("dd/MM/yyyy");
                    codegenew();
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

        private void TxtPFEmployeer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtPFEmployeer.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPFEmployeer_Validated(object sender, EventArgs e)
        {
            try
            {
                BtnProcess_Click("{System.Windows.Forms.Button, Text: P&rocess}", e);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SystemJV");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SystemJV");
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
                        //MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SystemJV");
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

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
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

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSPurchaseOrderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("VoucherNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SystemJV");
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

        private void TxtSPurchaseOrderNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("VoucherNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SystemJV");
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

        private void TxtSPurchaseOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("VoucherNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SystemJV");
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

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSPurchaseOrderNo.Clear();
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPurchaseOrderNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSPurchaseOrderNo.Text != "")
                {
                    //GrdEditSupplierPO.Rows.Clear();
                    DataTable DtFill = new DataTable();
                    DtFill = BL.SelectSystemJV(TxtSPurchaseOrderNo.Text, "", MdlAuto.StrAccYear, "", "TextChanged");
                    if (DtFill.Rows.Count > 0)
                    {
                        //for (int i = 0; i < DtFill.Rows.Count; i++)
                        //{
                        //    GrdEditSupplierPO.Rows.Add();
                        //    GrdEditSupplierPO.Rows[i].Cells[0].Value = DtFill.Rows[0]["VoucherNo"].ToString();
                        //    GrdEditSupplierPO.Rows[i].Cells[1].Value = DtFill.Rows[0]["VoucherDate"].ToString();
                        //    GrdEditSupplierPO.Rows[i].Cells[2].Value = DtFill.Rows[0]["Month"].ToString();
                        //    GrdEditSupplierPO.Rows[i].Cells[3].Value = DtFill.Rows[0]["Year"].ToString();
                        //    GrdEditSupplierPO.Rows[i].Cells[4].Value = DtFill.Rows[0]["LocationCode"].ToString();

                        //}
                        GrdEditSupplierPO.AutoGenerateColumns = false;
                        GrdEditSupplierPO.DataSource = DtFill;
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

        private void GrdAccount_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdAccount);
        }

        private void GrdAccount_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdAccount);
        }

        private void GrdEditSupplierPO_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdEditSupplierPO);
        }

        private void GrdEditSupplierPO_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdEditSupplierPO);
        }

        private void TxtLocationCode_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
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

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void txtESI_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtESI_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TpSystemJV, e);
            base.OnKeyDown(e);

        }

        private void GrdAccount_Enter(object sender, EventArgs e)
        {
          
        }

        private void GrdAccount_Leave(object sender, EventArgs e)
        {
           
        }

        private void GrdAccount_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            Caltot();
        }

        private void GrdAccount_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            Caltot();
        }

        private void TxtVoucherDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtVoucherDate);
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
    }
}
