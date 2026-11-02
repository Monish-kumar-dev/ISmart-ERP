using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmContraEntry : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();

        String CrEntryCode = "";
       string FlagG="GC";
       public FrmContraEntry()
       {
           InitializeComponent();
           new FormBorderizer(this.Controls);
          // DTP3.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
           //DTP3.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
           //DTP4.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
          // DTP4.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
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
                txtSLocationCode.ForeColor = Color.Gray;
                txtSLocationCode.Text = "Press F1 For Help";
                this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

                TxtSVocherNo.ForeColor = Color.Gray;
                TxtSVocherNo.Text = "Press F1 For Help";
                this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
                this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);

                txtSAccName.ForeColor = Color.Gray;
                txtSAccName.Text = "Press F1 For Help";
                this.txtSAccName.Leave += new System.EventHandler(this.txtSAccName_Leave);
                this.txtSAccName.Enter += new System.EventHandler(this.txtSAccName_Enter);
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
                    FlagG = "GC";
                    txtCodeGen.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_ContraEntry", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", txtCodeGen.Text, "AccountYear", MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_ContraEntry", "IncNo", "LocationCode", TxtLocationCode.Text,"AccountYear", MdlAuto.StrAccYear);
                    }
                    TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                    TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtAmount.Text = "0.00";
                    txtBankCharges.Text = "0.00";
                    txtForexChanges.Text = "0.00";
                    RadCashWithdraw.Checked = true;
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
                if (TxtLocationCode.Text != "")
                {
                    FlagG = "GC";
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        _intIncNo = SW.SWGetMaxCodeThree("Tbl_ContraEntry", "IncNo", "LocationCode", TxtLocationCode.Text, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_ContraEntry", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", MdlAuto.StrAccYear);
                    }
                    TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                    //TxtVoucherDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtAmount.Text = "0.00";
                    txtBankCharges.Text = "0.00";
                    txtForexChanges.Text = "0.00";
                    RadCashWithdraw.Checked = true;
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
        private void FrmContraEntry_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdContraEntry);
                SW.SWRowHeaderNo(GrdContraEntry);
                SW.SetFunctionalrights("Accounts", "Contra");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectContraEntry("","PayeeAutoComplete","","","","","");
                SW.SWSetAutoCompleteTextBox(txtPayeeName, DtSelect);
                DtSelect = BL.SelectContraEntry("", "CheqnoAutoComplete","","","","","");
                SW.SWSetAutoCompleteTextBox(TxtChequeNo, DtSelect);
                //*****//
                RadCashWithdraw.Checked = true;
                DTP1.Enabled = true;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                FillGrid();
                Digit();
                TxtLocationCode.Focus();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                }

                DtData = new DataTable();
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("LocationName", typeof(string)));
                DtData.Columns.Add(new DataColumn("CostCentreCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("CostCenterName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmContraEntry_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmContraEntry_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Contra");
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
                if (TxtVoucherNo.Text == "")
                {
                    MessageBox.Show("Vocher No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtVoucherNo.Focus();
                }
                if (TxtAmount.Text == "0.00")
                {
                    MessageBox.Show("Amount should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtAmount.Focus();
                }
                else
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
                SW.SetFunctionalrights("Accounts", "Contra");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);                   
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    BtnUpdatePayee.Visible = false;
                    DTP1.Enabled = true;
                    LblConvertionValue.Visible = false;
                    TxtConvertionValue.Visible = false;
                    TxtConvertionAmount.Visible = false;
                    TxtConvertionValue.Tag = "";
                    TxtConvertionValue.Text = "1.00";
                    TxtLocationCode.Focus();
                    DtData.Rows.Clear();
                    Digit();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSVocherNo.Clear();
                txtSAccCode.Clear();
                txtSAccName.Clear();
                txtSLocationCode.Clear();
                txtSLocationName.Clear();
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Voucher":

                        string str = " Select distinct  a.VoucherNo,a.VoucherDate,c.LocationName From Tbl_ContraEntry a,Tbl_CashBank b,Tbl_Location C  where A.LocationCode = C.LocationCode and a.ByAccountCode=b.AccCode and a.AccountYear='" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        
                         if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                         if (txtSAccCode.Text != "")
                        {
                            str = str + "and" + " " + "b.AccCode=" + "'" + txtSAccCode.Text + "'";
                        }

                         SW.SWComSearch(str, "Voucher", "a.VoucherNo", "a.VoucherDate", this, "Where", "Voucher No", "Voucher Date", "Desc", "c.LocationName", "Location Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Loct":
                        string str1 = " Select distinct a.LocationCode,b.LocationName From Tbl_ContraEntry a,Tbl_Location b,Tbl_CashBank c where a.LocationCode=b.LocationCode and a.ByAccountCode=c.AccCode and a. AccountYear= '" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (txtSAccCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "c.AccCode=" + "'" + txtSAccCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "Loct", "a.LocationCode", "b.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "Account":
                        string str2 = " Select distinct b.AccCode,a.ByAccountName From Tbl_ContraEntry a,Tbl_CashBank b where a.ByAccountCode=b.AccCode and a.AccountYear= '" + MdlAuto.StrAccYear + "' and a.VoucherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVocherNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.VoucherNo=" + "'" + TxtSVocherNo.Text + "'";
                        }
                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "Account", "b.AccCode", "b.ByAccountName", this, "where", "Account code", "Account Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;




                    case "ByAccount":
                        if (RadCashWithdraw.Checked == true || radCashTransfer.Checked == true)
                        {
                            SW.SWComSearch("Select Distinct a.AccCode,a.AccName from Tbl_CashBank as a,Tbl_Account as b where a.AccCode=b.AccCode and a.Account='Cash A/c' and a.AccCode<>'" + TxtToAccountCode.Text + "' and b.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "ByAccount", "a.AccCode", "a.AccName", this, "where", "By Account Code", "By Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if (RadCashDeposit.Checked == true || RadCheque.Checked == true || ChkNEFT.Checked == true)
                        {
                            SW.SWComSearch("Select Distinct a.AccCode,a.AccName from Tbl_CashBank as a,Tbl_Account as b where a.AccCode=b.AccCode and a.Account='Bank A/c' and a.AccCode<>'" + TxtToAccountCode.Text + "' and b.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "ByAccount", "a.AccCode", "a.AccName", this, "where", "By Account Code", "By Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "ToAccount":
                        if (RadCashWithdraw.Checked == true || RadCheque.Checked == true || ChkNEFT.Checked == true)
                        {
                            SW.SWComSearch("Select Distinct a.AccCode,a.AccName from Tbl_CashBank as a,Tbl_Account as b where a.AccCode=b.AccCode and a.Account='Bank A/c' and a.AccCode<>'" + TxtByAccountCode.Text + "' and b.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "ToAccount", "a.AccCode", "a.AccName", this, "where", "To Account Code", "To Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if (RadCashDeposit.Checked == true || radCashTransfer.Checked == true)
                        {
                            SW.SWComSearch("Select Distinct a.AccCode,a.AccName from Tbl_CashBank as a,Tbl_Account as b where a.AccCode=b.AccCode and a.Account='Cash A/c' and a.AccCode<>'" + TxtByAccountCode.Text + "' and b.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "ToAccount", "a.AccCode", "a.AccName", this, "where", "To Account Code", "To Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Location":
//                        SW.SWComSearch("select distinct A.CostCenterCode,A.CostCenterName,A.LocationCode,B.LocationName,A.StateName from Tbl_CostCenter A,Tbl_Location B where A.LocationCode = B.LocationCode", "Location", "CostCenterCode", "CostCenterName", this, "", "Cost Center Code", "Cost Center Name", "ASC", "Location", "Location", "StateName", "State Name", "", "", "", "", "", "", "", 0, "");
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Voucher":
                        TxtSVocherNo.Text = FrmView.listvar;
                        break;

                    case "Loct":

                        txtSLocationCode.Text = FrmView.listvar;
                        txtSLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Account":
                        txtSAccCode.Text = FrmView.listvar;
                        txtSAccName.Text = FrmView.ListSubVar;
                        break;

                    case "ByAccount":
                        TxtByAccountCode.Text = FrmView.listvar;
                        TxtByAccountName.Text = FrmView.ListSubVar;
                        break;

                    case "ToAccount":
                        TxtToAccountCode.Text = FrmView.listvar;
                        TxtToAccountName.Text = FrmView.ListSubVar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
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
                    FlagG = "GC";
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_ContraEntry", "IncNo", "LocationCode", TxtLocationCode.Text, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "AccountYear", MdlAuto.StrAccYear);
                    TxtVoucherNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo)) + FlagG;
                }
                string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;// +"/" + TxtAccountYear.Text;

                String Withdraw;
                if (Convert.ToString(RadCashWithdraw.Checked) == "True")
                {
                    Withdraw = "1";
                }
                else
                {
                    Withdraw = "0";
                }
                String Deposite;
                if (Convert.ToString(RadCashDeposit.Checked) == "True")
                {
                    Deposite = "1";
                }
                else
                {
                    Deposite = "0";
                }
                String Cheque;
                if (Convert.ToString(RadCheque.Checked) == "True")
                {
                    Cheque = "1";
                }
                else
                {
                    Cheque = "0";
                }
                String NEFT;
                if (Convert.ToString(ChkNEFT.Checked) == "True")
                {
                    NEFT = "1";
                }
                else
                {
                    NEFT = "0";
                }
                int CashTrans = 0;
                if (Convert.ToString(radCashTransfer.Checked) == "True")
                {
                    CashTrans = 1;
                }
                else
                {
                    CashTrans = 0;
                }
                String StrFlag;
                if (RadCashDeposit.Checked == true)
                {
                    StrFlag = "D";
                }

                else if (RadCheque.Checked == true)
                {
                    StrFlag = "C";
                }
                else
                {
                    StrFlag = "W";
                }
                String AccPayee;
                if (Convert.ToString(ChkAccPayee.Checked) == "True")
                {
                    AccPayee = "1";
                }
                else
                {
                    AccPayee = "0";
                }
                String Cancel = "";
                if (ChkCancel.Checked == true)
                {
                    Cancel = "1";
                }
                else
                {
                    Cancel = "0";
                }

                if (TxtConvertionValue.Text == "") TxtConvertionValue.Text = "0.00";
                if (TxtConvertionAmount.Text == "") TxtConvertionAmount.Text = "0.00";
                DtAllocate = DtData;

                dt = BL.ContraEntry(com.ToString(), TxtVoucherDate.Text, TxtAccountYear.Text, TxtVoucherNo.Text.ToString().Substring(0, 5), Withdraw, Deposite, Cheque,
                TxtByAccountCode.Text, TxtByAccountName.Text, TxtToAccountCode.Text, TxtToAccountName.Text, TxtAmount.Text, TxtChequeNo.Text,
                TxtNarration.Text, TxtAmountInWords.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), StrFlag,
                FlagType, txtCodeGen.Text, FlagG, txtPayeeName.Text, AccPayee, TxtConvertionValue.Text, TxtConvertionAmount.Text, Cancel, TxtCancelReason.Text,
                CmbPaymentType.Text, NEFT, txtBankCharges.Text, txtForexChanges.Text, TxtLocationCode.Text, DtAllocate, CashTrans);

               
                DataTable DeleteDtData = new DataTable();
                DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GC", "Delete");
                
                if (ChkCancel.Checked == false)
                {

                    dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, TxtByAccountCode.Text, "", TxtAmount.Text, "", TxtChequeNo.Text, TxtNarration.Text, "GC", "", TxtAccountYear.Text, TxtVoucherDate.Text, "", "0", TxtToAccountCode.Text, "", "0", FlagType, TxtConvertionAmount.Text);
                    dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, "", TxtToAccountCode.Text, TxtAmount.Text, "", TxtChequeNo.Text, TxtNarration.Text, "GC", "", TxtAccountYear.Text, TxtVoucherDate.Text, "", "0", TxtByAccountCode.Text, "", "0", FlagType, TxtConvertionAmount.Text);
                }
                else
                {
                    DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "GC", "Delete");
                }

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                    string PaidByAccount = TxtByAccountCode.Text;
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    MessageBox.Show("Your Voucher Number is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    DTP1.Enabled = true;
                    LblConvertionValue.Visible = false;
                    DtData.Rows.Clear();
                    TxtConvertionValue.Visible = false;
                    TxtConvertionAmount.Visible = false;
                    TxtConvertionValue.Tag = "";
                    TxtConvertionValue.Text = "1.00";
                    //***Auto Complete
                    DataTable DtSelect = new DataTable();
                    DtSelect = BL.SelectContraEntry("", "PayeeAutoComplete", "", "", "", "", "");
                    SW.SWSetAutoCompleteTextBox(txtPayeeName, DtSelect);
                    DtSelect = BL.SelectContraEntry("", "CheqnoAutoComplete", "", "", "", "", "");
                    SW.SWSetAutoCompleteTextBox(TxtChequeNo, DtSelect);
                    //*****//
                    if (MessageBox.Show("Do you want to Print Voucher?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView Report1 = new FrmRptView("Reports//Contra.rpt", ("({Tbl_ContraEntry.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                        Report1.Show();
                    }
                    if (MessageBox.Show("Do you want to Print Cheque?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        //if (PaidByAccount == "A00534")
                        //{
                        //    FrmRptView Report3 = new FrmRptView("Reports//ContraHDFCChq.rpt", ("({Tbl_ContraEntry.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                        //    Report3.Show();
                        //}
                        //else
                        //{
                        //    FrmRptView Report1 = new FrmRptView("Reports//ContraSBIChq.rpt", ("({Tbl_ContraEntry.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                        //    Report1.Show();
                        //}


                        if (PaidByAccount == "A00534")
                        {
                            FrmRptView Report3 = new FrmRptView("Reports//HDFCBankCon.rpt", ("({Tbl_ContraEntry.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                            Report3.Show();
                        }

                        else if (PaidByAccount == "A00208" || PaidByAccount == "A00209")
                        {
                            FrmRptView Report3 = new FrmRptView("Reports//ShinanBankCon.rpt", ("({Tbl_ContraEntry.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                            Report3.Show();
                        }
                        else
                        {
                            FrmRptView Report1 = new FrmRptView("Reports//bankayCUBChqCon.rpt", ("({Tbl_ContraEntry.VoucherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                            Report1.Show();
                        }



                    }
                    
                    SW.SetFunctionalrights("Accounts", "Contra");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                   
                    
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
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

        private void DeleteTable()
        {
            try
            {
                String StrDeleteErrorResult;
                DataTable DeleteDtData = new DataTable();
                String Flg = "GC";
                DeleteDtData = BL.SelectGACTransaction(txtCodeGen.Text + TxtVoucherNo.Text, Flg, "Delete");
                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(string VoucherNo, String Type)
        {
            try
            {
                //string VocherNo = Convert.ToString(GrdContraEntry.CurrentRow.Cells[0].Value);
               // String LocationCode = Convert.ToString(GrdContraEntry.CurrentRow.Cells[8].Value);
                dt = BL.SelectContraEntry(VoucherNo, "SelectHd", "", "", "", TxtLocationCode.Text, "");
                if (dt.Rows.Count > 0)
                {
                    TxtVoucherDate.Text = Convert.ToDateTime(dt.Rows[0]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                    txtCodeGen.Text = dt.Rows[0]["Codegen"].ToString();
                    TxtAccountYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    CmbPaymentType.Text = dt.Rows[0]["PaymentType"].ToString();
                    if (dt.Rows[0]["RadCashWithdrawal"].ToString() == "1")
                    {
                        RadCashWithdraw.Checked = true;
                    }
                    else
                    {
                        RadCashWithdraw.Checked = false;
                    }
                    if (dt.Rows[0]["RadCashDeposit"].ToString() == "1")
                    {
                        RadCashDeposit.Checked = true;
                    }
                    else
                    {
                        RadCashDeposit.Checked = false;
                    }
                    if (dt.Rows[0]["RadCashTransfer"].ToString() == "1")
                    {
                        radCashTransfer.Checked = true;
                    }
                    else
                    {
                        radCashTransfer.Checked = false;
                    }
                    if (dt.Rows[0]["RadCheque"].ToString() == "1")
                    {
                        RadCheque.Checked = true;
                    }
                    else
                    {
                        RadCheque.Checked = false;
                    }
                    if (dt.Rows[0]["NEFT"].ToString() == "1")
                    {
                        ChkNEFT.Checked = true;
                    }
                    else
                    {
                        ChkNEFT.Checked = false;
                    }
                    if (dt.Rows[0]["AccPayee"].ToString() == "1")
                    {
                        ChkAccPayee.Checked = true;
                    }
                    else
                    {
                        ChkAccPayee.Checked = false;
                    }
                    txtCodeGen.Text = dt.Rows[0]["Codegen"].ToString();
                    TxtByAccountCode.Text = dt.Rows[0]["ByAccountCode"].ToString();
                    TxtByAccountName.Text = dt.Rows[0]["ByAccountName"].ToString();
                    TxtToAccountCode.Text = dt.Rows[0]["ToAccountCode"].ToString();
                    TxtToAccountName.Text = dt.Rows[0]["ToAccountName"].ToString();
                    TxtAmount.Text = dt.Rows[0]["Amount"].ToString();
                    TxtChequeNo.Text = dt.Rows[0]["ChequeNo"].ToString();
                    TxtNarration.Text = dt.Rows[0]["Narration"].ToString();
                    TxtAmountInWords.Text = dt.Rows[0]["AmountInWords"].ToString();
                    txtPayeeName.Text = dt.Rows[0]["PayeeName"].ToString();
                    TxtConvertionValue.Text = dt.Rows[0]["ConvertionValue"].ToString();
                    TxtConvertionAmount.Text = dt.Rows[0]["ConvertionAmount"].ToString();
                    if (dt.Rows[0]["BankCharges"].ToString() == "")
                    {
                        txtBankCharges.Text = "0.00";
                    }
                    else
                    {
                        txtBankCharges.Text = dt.Rows[0]["BankCharges"].ToString();
                    }

                    if (dt.Rows[0]["ForexChange"].ToString() == "")
                    {
                        txtForexChanges.Text = "0.00";
                    }
                    else
                    {
                        txtForexChanges.Text = dt.Rows[0]["ForexChange"].ToString();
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
                    TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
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
                GrdContraEntry.Rows.Clear();
               
                dt = BL.SelectContraEntry("", "FillGrid", MdlAuto.StrAccYear, "", "","","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdContraEntry.Rows.Add();
                        GrdContraEntry.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdContraEntry.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdContraEntry.Rows[i].Cells[2].Value = dt.Rows[i]["ByAccountName"].ToString();
                        GrdContraEntry.Rows[i].Cells[3].Value = dt.Rows[i]["ToAccountName"].ToString();
                        GrdContraEntry.Rows[i].Cells[4].Value = dt.Rows[i]["Amount"].ToString();
                        GrdContraEntry.Rows[i].Cells[8].Value = dt.Rows[i]["LocationCode"].ToString();
                        
                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdContraEntry.Rows[i].Cells[8].Value.ToString());
                        GrdContraEntry.Rows[i].Cells[5].Value = LocationName;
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

        private void FillGrid1()
        {
            try
            {
                GrdContraEntry.Rows.Clear();

                dt = BL.SelectContraEntry("", "FillGrid1", MdlAuto.StrAccYear, "", "", "","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdContraEntry.Rows.Add();
                        GrdContraEntry.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                        GrdContraEntry.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdContraEntry.Rows[i].Cells[2].Value = dt.Rows[i]["ByAccountName"].ToString();
                        GrdContraEntry.Rows[i].Cells[3].Value = dt.Rows[i]["ToAccountName"].ToString();
                        GrdContraEntry.Rows[i].Cells[4].Value = dt.Rows[i]["Amount"].ToString();
                        GrdContraEntry.Rows[i].Cells[8].Value = dt.Rows[i]["LocationCode"].ToString();

                        string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdContraEntry.Rows[i].Cells[8].Value.ToString());
                        GrdContraEntry.Rows[i].Cells[5].Value = LocationName;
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

        private void TbCtrlContraEntry_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlContraEntry.SelectedTab.Text == "Edit")
                {
                    SW.SetFunctionalrights("Accounts", "Contra");
                    SW.SWCntrlsClear(this);
                    FillGrid1();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    }
                    Watermark();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        TxtLocationCode.Focus();
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        StrAction = "Save";
                    }
                    if (StrAction == "Update")
                    {
                        if (MdlAuto.StrUpate == "0")
                        {
                            BtnUpdatePayee.Visible = true;
                        }
                        else
                        {
                            BtnUpdatePayee.Visible = false;
                        }
                    }
                    else
                    {
                        BtnUpdatePayee.Visible = false;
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

        private void GrdContraEntry_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdContraEntry.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdContraEntry.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Accounts", "Contra");
                        DtData.Rows.Clear();
                        //FrmContraEntry_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP1.Enabled = false;
                        TxtLocationCode.Text = Convert.ToString(GrdContraEntry.CurrentRow.Cells[8].Value);
                        string Vouch = Convert.ToString(GrdContraEntry.CurrentRow.Cells[0].Value);
                        TxtVoucherNo.Text = Vouch.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        //TxtCostCentre.Text = GrdContraEntry.CurrentRow.Cells[5].Value.ToString();
                        TxtLocationName.Text = GrdContraEntry.CurrentRow.Cells[5].Value.ToString();
                        DisplayHeaderTable(Vouch, "SelectHd");
                        DisplayCostCentre(Vouch, "SelectCostCentre");
                        TbCtrlContraEntry.SelectedTab = Add;                       
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdContraEntry.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Accounts", "Contra");
                        //FrmContraEntry_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            String LocationCode = Convert.ToString(GrdContraEntry.CurrentRow.Cells[8].Value);
                            DeleteDtData = BL.SelectContraEntry(Convert.ToString(GrdContraEntry.CurrentRow.Cells[0].Value), "Delete", "", "", "", LocationCode,"");
                            DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdContraEntry.CurrentRow.Cells[0].Value), "GC", "Delete");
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
                                DtSelect = BL.SelectContraEntry("", "PayeeAutoComplete", "", "", "","","");
                                SW.SWSetAutoCompleteTextBox(txtPayeeName, DtSelect);
                                DtSelect = BL.SelectContraEntry("", "CheqnoAutoComplete", "", "", "","","");
                                SW.SWSetAutoCompleteTextBox(TxtChequeNo, DtSelect);
                                //*****//
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid1();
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

        private void GrdContraEntry_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdContraEntry);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdContraEntry_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdContraEntry);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSVocherNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Voucher");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void TxtSVocherNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtSVocherNo.Text == "Press F1 For Help")
                {
                    TxtSVocherNo.Text = "";
                    TxtSVocherNo.ForeColor = Color.Black;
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

        private void TxtSVocherNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtSVocherNo.Text.Length == 0)
                {
                    TxtSVocherNo.Text = "Press F1 For Help";
                    TxtSVocherNo.ForeColor = Color.LightGray;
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

        private void TxtSVocherNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Voucher");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void TxtSVocherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Voucher");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void TxtSVocherNo_TextChanged(object sender, EventArgs e)
        {
           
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
           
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
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            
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

        private void TxtAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtAmount.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmount_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String Amtwords;
                Amtwords = SW.SWAmtToWord(Convert.ToString(Convert.ToDouble(TxtAmount.Text).ToString("0.00")));
                TxtAmountInWords.Text = Amtwords.ToString();
                if (TxtConvertionValue.Text == "") TxtConvertionValue.Text = "0.00";
                if (TxtAmount.Text == "") TxtAmount.Text = "0.00";
                string ByAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtByAccountCode.Text);
                string toAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtToAccountCode.Text);
                if ((ByAccountCurrencyCode != "INR") && (toAccountCurrencyCode == "INR"))
                {
                    TxtConvertionAmount.Text = Math.Round((Convert.ToDouble(TxtAmount.Text) * Convert.ToDouble(TxtConvertionValue.Text)), 2).ToString();
                }
                else if ((ByAccountCurrencyCode == "INR") && (toAccountCurrencyCode != "INR"))
                {
                    TxtConvertionAmount.Text = Math.Round((Convert.ToDouble(TxtAmount.Text) / Convert.ToDouble(TxtConvertionValue.Text)), 2).ToString();
                }
                else
                {
                    TxtConvertionAmount.Text = (Convert.ToDouble(TxtAmount.Text) * Convert.ToDouble(TxtConvertionValue.Text)).ToString();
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
                TxtVoucherDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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

        private void TxtByAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ByAccount");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void TxtByAccountCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtByAccountName, LblF1Help, 0);               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtByAccountCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ByAccount");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void TxtByAccountCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ByAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void TxtByAccountCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblF1Help.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ToAccount");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void TxtToAccountCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtToAccountName, LblF1Help, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToAccountCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ToAccount");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void TxtToAccountCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ToAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void TxtToAccountCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblF1Help.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVoucherDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGennew();
                    string strmaxdate = "";
                    strmaxdate = SW.SWGetMaxDate("Tbl_ContraEntry", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
                    if (strmaxdate != "")
                    {
                        if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
                        {
                            TxtVoucherDate.Text = "";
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

        private void DTP1_Leave(object sender, EventArgs e)
        {
            ////try
            ////{
            ////    string strmaxdate = "";
            ////    if (strmaxdate != "")
            ////    {
            ////        strmaxdate = SW.SWGetMaxDate("Tbl_ContraEntry", "VoucherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
            ////        if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
            ////        {
            ////            TxtVoucherDate.Text = "";
            ////            MessageBox.Show("Invalid Date");
            ////        }
            ////    }
            ////}
            ////catch (Exception ex)
            ////{
            ////    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            ////    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            ////    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            ////    MessageBox.Show(ex.Message.ToString());
            ////}
        }

        private void FrmContraEntry_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Contra Entry", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Contra Entry", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void BtnUpdatePayee_Click(object sender, EventArgs e)
        {
            try
            {
                string com = txtCodeGen.Text + TxtVoucherNo.Text;
                dt = BL.UpdatePayee(com.ToString(), txtPayeeName.Text, "ContraEntry");

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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

        private void TxtByAccountCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtByAccountCode.Text != "")
                {
                    if (TxtToAccountCode.Text != "")
                    {
                        String ByAccountCurrencyCode, ToAccountCurrencyCode;
                        ByAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtByAccountCode.Text);
                        ToAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtToAccountCode.Text);
                        if ((ByAccountCurrencyCode != ToAccountCurrencyCode) && (ByAccountCurrencyCode != "") && (ToAccountCurrencyCode != ""))
                        {
                            LblConvertionValue.Visible = true;
                            TxtConvertionValue.Visible = true;
                            TxtConvertionAmount.Visible = true;
                            TxtConvertionValue.Tag = "N Convertion Value";
                            TxtConvertionValue.Text = "0.00";
                        }
                        else
                        {
                            LblConvertionValue.Visible = false;
                            TxtConvertionValue.Visible = false;
                            TxtConvertionAmount.Visible = false;
                            TxtConvertionValue.Tag = "";
                            TxtConvertionValue.Text = "1.00";
                        }
                    }
                    if (TxtByAccountCode.Text == "A00037")
                    {
                        CrEntryCode = "A00092";
                    }
                    else if (TxtByAccountCode.Text == "A00035")
                    {
                        CrEntryCode = "A00093";
                    }
                    else if (TxtByAccountCode.Text == "A00036")
                    {
                        CrEntryCode = "A00094";
                    }
                    else if (TxtByAccountCode.Text == "A00043")
                    {
                        CrEntryCode = "A00095";
                    }
                    else
                    {
                        CrEntryCode = "";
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

        private void TxtToAccountCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtByAccountCode.Text != "")
                {
                    if (TxtToAccountCode.Text != "")
                    {
                        String ByAccountCurrencyCode, ToAccountCurrencyCode;
                        ByAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtByAccountCode.Text);
                        ToAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtToAccountCode.Text);
                        if ((ByAccountCurrencyCode != ToAccountCurrencyCode) && (ByAccountCurrencyCode!="") && (ToAccountCurrencyCode!=""))
                        {
                            LblConvertionValue.Visible = true;
                            TxtConvertionValue.Visible = true;
                            TxtConvertionAmount.Visible = true;
                            TxtConvertionValue.Tag = "N Convertion Value";
                            TxtConvertionValue.Text = "0.00";
                        }
                        else
                        {
                            LblConvertionValue.Visible = false;
                            TxtConvertionValue.Visible = false;
                            TxtConvertionAmount.Visible = false;
                            TxtConvertionValue.Tag = "";
                            TxtConvertionValue.Text = "1.00";
                        }
                    }
                }

                if (StrAction == "Save")
                {
                    if (RadCheque.Checked == true)
                    {
                        String CheckNo = "0";
                        dt = BL.SelectContraEntry(TxtToAccountCode.Text, "AcctxtChng","","","","","");
                        //qry = "select min(CheckNo) from ViwChequeList where BankCode='" + TxtToAccountCode.Text + "'";
                        if (dt.Rows.Count>0)
                        {
                            if (dt.Rows[0][0].ToString() == "")
                            {
                                CheckNo = "0";
                            }
                            else
                            {
                                CheckNo = (dt.Rows[0][0].ToString());
                            }
                        }
                        if (CheckNo == "0")
                        {
                            TxtChequeNo.Text = "";
                        }
                        else
                        {
                            if (CmbPaymentType.Text == "Cheque")
                            {
                                TxtChequeNo.Text = CheckNo.ToString();
                            }
                            else
                            {
                                TxtChequeNo.Text = "";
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

        private void TxtConvertionValue_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtConvertionValue.Text == "") TxtConvertionValue.Text = "0.00";
                if (TxtAmount.Text == "") TxtAmount.Text = "0.00";
                string ByAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtByAccountCode.Text);
                string toAccountCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtToAccountCode.Text);
                if ((ByAccountCurrencyCode != "INR") &&(toAccountCurrencyCode=="INR"))
                {
                    TxtConvertionAmount.Text = Math.Round((Convert.ToDouble(TxtAmount.Text) * Convert.ToDouble(TxtConvertionValue.Text)), 2).ToString();
                }
                else if ((ByAccountCurrencyCode == "INR") && (toAccountCurrencyCode != "INR"))
                {
                    TxtConvertionAmount.Text = Math.Round((Convert.ToDouble(TxtAmount.Text) / Convert.ToDouble(TxtConvertionValue.Text)), 2).ToString();
                }
                else
                {
                    TxtConvertionAmount.Text = (Convert.ToDouble(TxtAmount.Text) * Convert.ToDouble(TxtConvertionValue.Text)).ToString();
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

        private void RadCheque_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (RadCheque.Checked == true)
                {
                    CmbPaymentType.Text = "Cheque";
                }
                else
                {
                    CmbPaymentType.Text = "";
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

        private void ChkNEFT_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkNEFT.Checked == true)
                {
                    CmbPaymentType.Text = "NEFT";
                }
                else
                {
                    CmbPaymentType.Text = "";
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

        private void txtBankCharges_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtBankCharges_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtBankCharges.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtForexChanges_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtForexChanges.Text, e);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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
                        Callsearch("CostCenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtLocationName, LblCostHelp, 0);
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblCostHelp.Visible = false;
            CodeGen();
        }

        public void DisplayCostCentre(String VocherNo, String Type)
        {
            try
            {
                DataTable dtCost = new DataTable();
                GrdCostCenter.Rows.Clear();
                dtCost = BL.SelectContraEntry(VocherNo, "SelectCostCentre", "", "", "", "","");
                DtData = dtCost;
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
            if (TxtAmount.Text == "") TxtAmount.Text = "0.00";
            if (txtTotalAmount.Text == "") txtTotalAmount.Text = "0.00";
            if (TxtTotCostCenter.Text == "") TxtTotCostCenter.Text = "0.00";
            if (txtBankCharges.Text == "") txtBankCharges.Text = "0.00";
            if (txtForexChanges.Text == "") txtForexChanges.Text = "0.00";
        }

        private void btnCostCenter_Click(object sender, EventArgs e)
        {
            Digit();
            if (TxtAmount.Text != "" & TxtAmount.Text != "0.00")
            {
                PnlCostCenter.Visible = true;
                PnlCostCenter.BringToFront();
                txtTotalAmount.Text = (Convert.ToDouble(TxtAmount.Text)).ToString();
                GrdCostCenter.Rows.Clear();
                if (DtData.Rows.Count > 0)
                {
                    GrdCostCenter.Rows.Clear();
                    for (int i = 0; i < DtData.Rows.Count; i++)
                    {
                        GrdCostCenter.Rows.Add();
                        GrdCostCenter.Rows[i].Cells[0].Value = DtData.Rows[i]["LocationCode"].ToString();
                        GrdCostCenter.Rows[i].Cells[1].Value = DtData.Rows[i]["LocationName"].ToString();
                        GrdCostCenter.Rows[i].Cells[2].Value = DtData.Rows[i]["CostCentreCode"].ToString();
                        GrdCostCenter.Rows[i].Cells[3].Value = DtData.Rows[i]["CostCenterName"].ToString();
                        GrdCostCenter.Rows[i].Cells[4].Value = DtData.Rows[i]["Amount"].ToString();
                    }
                }
                else
                {
                    dt = BL.SelectContraEntry("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text,"");
                    if (dt.Rows.Count > 0)
                    {
                        GrdCostCenter.Rows.Clear();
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
            else
            {
                MessageBox.Show("Amount Should not be empty", SW.strCompanyName);
            }
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            if (Convert.ToDouble(txtTotalAmount.Text) == Convert.ToDouble(TxtTotCostCenter.Text))
            {
                DtData.Rows.Clear();
                string com = txtCodeGen.Text + TxtLocationCode.Text + TxtVoucherNo.Text;
                DataRow DRow = null;
                for (int i = 0; i < GrdCostCenter.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["VoucherNo"] = Convert.ToString(com);
                    DRow["LocationCode"] = Convert.ToString(GrdCostCenter.Rows[i].Cells[0].Value);
                    DRow["LocationName"] = Convert.ToString(GrdCostCenter.Rows[i].Cells[1].Value);
                    DRow["CostCentreCode"] = Convert.ToString(GrdCostCenter.Rows[i].Cells[2].Value);
                    DRow["CostCenterName"] = Convert.ToString(GrdCostCenter.Rows[i].Cells[3].Value);
                    DRow["Amount"] = Convert.ToString(GrdCostCenter.Rows[i].Cells[4].Value);
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                PnlCostCenter.Visible = false;
                PnlCostCenter.SendToBack();
            }
            else
            {
                MessageBox.Show("Amount is MisMatch", SW.strCompanyName);
            }
        }

        private void GrdCostCenter_CellEnter(object sender, DataGridViewCellEventArgs e)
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

        private void btnPnlCancel_Click(object sender, EventArgs e)
        {
           
                GrdCostCenter.Rows.Clear();
                PnlCostCenter.Visible = false;
                PnlCostCenter.SendToBack();
            
        }

        

        private void TxtAmount_Leave(object sender, EventArgs e)
        {
            Digit();
            //if (TxtAmount.Text != "" & TxtAmount.Text != "0.00")
            //{
            //    PnlCostCenter.Visible = true;
            //    PnlCostCenter.BringToFront();
            //    txtTotalAmount.Text = (Convert.ToDouble(TxtAmount.Text)).ToString();
            //    GrdCostCenter.Rows.Clear();
            //    if (DtData.Rows.Count > 0)
            //    {
            //        GrdCostCenter.Rows.Clear();
            //        for (int i = 0; i < DtData.Rows.Count; i++)
            //        {
            //            GrdCostCenter.Rows.Add();
            //            GrdCostCenter.Rows[i].Cells[0].Value = DtData.Rows[i]["LocationCode"].ToString();
            //            GrdCostCenter.Rows[i].Cells[1].Value = DtData.Rows[i]["LocationName"].ToString();
            //            GrdCostCenter.Rows[i].Cells[2].Value = DtData.Rows[i]["CostCentreCode"].ToString();
            //            GrdCostCenter.Rows[i].Cells[3].Value = DtData.Rows[i]["CostCenterName"].ToString();
            //            GrdCostCenter.Rows[i].Cells[4].Value = DtData.Rows[i]["Amount"].ToString();
            //        }
            //    }
            //    else
            //    {
            //        dt = BL.SelectContraEntry("", "CostCenter", MdlAuto.StrAccYear, "", "", TxtLocationCode.Text,"");
            //        if (dt.Rows.Count > 0)
            //        {
            //            GrdCostCenter.Rows.Clear();
            //            for (int i = 0; i < dt.Rows.Count; i++)
            //            {
            //                GrdCostCenter.Rows.Add();
            //                GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
            //                GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
            //                GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
            //                GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
            //                GrdCostCenter.Rows[i].Cells[4].Value = "0.00";
            //            }
            //        }
            //    }
            //}
            //else
            //{
            //    MessageBox.Show("Amount Should not be empty", SW.strCompanyName);
            //}
        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Loct");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void txtSLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (txtSAccName.Text == "Press F1 For Help")
                {
                    txtSAccName.Text = "";
                    txtSAccName.ForeColor = Color.Black;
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

        private void txtSLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (txtSLocationCode.Text.Length == 0)
                {
                    txtSLocationCode.Text = "Press F1 For Help";
                    txtSLocationCode.ForeColor = Color.LightGray;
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

        private void txtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Loct");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void txtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back &&e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Loct");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void txtSAccName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void txtSAccName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (txtSAccName.Text == "Press F1 For Help")
                {
                    txtSAccName.Text = "";
                    txtSAccName.ForeColor = Color.Black;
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

        private void txtSAccName_Leave(object sender, EventArgs e)
        {
            try
            {
                if (txtSAccName.Text.Length == 0)
                {
                    txtSAccName.Text = "Press F1 For Help";
                    txtSAccName.ForeColor = Color.LightGray;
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

        private void txtSAccName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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

        private void txtSAccName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContraEntry");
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
        private void Emp()
        {
            try
            {
                if (txtSLocationCode.Text == "Press F1 For Help")
                {
                    txtSLocationCode.Text = "";
                }
                if (TxtSVocherNo.Text == "Press F1 For Help")
                {
                    TxtSVocherNo.Text = "";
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
                if (txtSLocationCode.Text == "")
                {
                    txtSLocationCode.ForeColor = Color.Gray;
                    txtSLocationCode.Text = "Press F1 For Help";
                    this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                    this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

                }
                if (TxtSVocherNo.Text == "")
                {
                    TxtSVocherNo.ForeColor = Color.Gray;
                    TxtSVocherNo.Text = "Press F1 For Help";
                    this.TxtSVocherNo.Leave += new System.EventHandler(this.TxtSVocherNo_Leave);
                    this.TxtSVocherNo.Enter += new System.EventHandler(this.TxtSVocherNo_Enter);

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
        private void Fill()
        {
            try
            {
               
                   
                    //String LocationCode = Convert.ToString(GrdContraEntry.CurrentRow.Cells[8].Value);
                    dt = BL.SelectContraEntry(TxtSVocherNo.Text, "BtnProcess", MdlAuto.StrAccYear,TxtFrom.Text,TxtTo.Text,txtSLocationCode.Text,txtSAccCode.Text);
                    GrdContraEntry.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdContraEntry.Rows.Add();
                            GrdContraEntry.Rows[i].Cells[0].Value = dt.Rows[i]["VoucherNo"].ToString();
                            GrdContraEntry.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdContraEntry.Rows[i].Cells[2].Value = dt.Rows[i]["ByAccountName"].ToString();
                            GrdContraEntry.Rows[i].Cells[3].Value = dt.Rows[i]["ToAccountName"].ToString();
                            GrdContraEntry.Rows[i].Cells[4].Value = dt.Rows[i]["Amount"].ToString();
                            GrdContraEntry.Rows[i].Cells[8].Value = dt.Rows[i]["LocationCode"].ToString();

                            string LocationName = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", GrdContraEntry.Rows[i].Cells[8].Value.ToString());
                            GrdContraEntry.Rows[i].Cells[5].Value = LocationName;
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

        private void BtnProcess1_Click(object sender, EventArgs e)
        {
            Emp();
            Fill();
            Emp1();
        }

        private void TxtAmount_Enter(object sender, EventArgs e)
        {
            TxtAmount.SelectAll();
        }

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts", "Contra");
            DtData.Rows.Clear();
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP1.Enabled = false;
            TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_ContraEntry", "VoucherNo", VoucherNo);
            string Vouch = VoucherNo;
            TxtVoucherNo.Text = Vouch.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
            TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
            DisplayHeaderTable(VoucherNo, "SelectHd");
            DisplayCostCentre(Vouch, "SelectCostCentre");
            SW.SWFormButtonStatus(this, "Update");
        }

        private void TxtNarration_Leave(object sender, EventArgs e)
        {
            label45.Visible = false;
            label46.Visible = false;
        }

        private void TxtNarration_Enter(object sender, EventArgs e)
        {
            label45.Visible = true;
            label46.Visible = true;
        
        }

        private void TxtNarration_KeyDown(object sender, KeyEventArgs e)
        {
            DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "ContraLastVoucher", "");
                if (Dt.Rows.Count > 0)
                {
                    TxtNarration.Text = Dt.Rows[0]["Narration"].ToString();
                }
            }
            else if (e.Alt && e.KeyCode == Keys.L)
            {
                if (TxtByAccountCode.Text != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(TxtByAccountCode.Text)))
                    {
                        string Acccode = Convert.ToString(TxtByAccountCode.Text);
                        Dt = BL.SelectNarration("", "ContraLastLedger", Acccode);
                        if (Dt.Rows.Count > 0)
                        {
                            TxtNarration.Text = Dt.Rows[0]["Narration"].ToString();
                        }
                        else
                        {
                            TxtNarration.Text = "";
                        }
                    }
                    else
                    {
                        TxtNarration.Text = "";
                    }
                }
            }
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlContraEntry, e);
            base.OnKeyDown(e);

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