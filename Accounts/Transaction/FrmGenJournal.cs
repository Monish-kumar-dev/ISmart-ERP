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
    public partial class FrmGenJournal : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int Flag_D_C_BR = 0; // 0 as Debit in New Ref // 1 as Credit in New Ref
        int IntIncNo;
        bool ChkFlag = true;
        DataTable dt = new DataTable();
        DataTable dt3 = new DataTable();
        SqlConnection con;
        string FlagG = "ADJ";
        string FlagByTo;
        DataTable DtData = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate = new DataTable();
        Double PTotalDebit = 0;
        public FrmGenJournal()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

                TxtSVoucherNo.ForeColor = Color.Gray;
                TxtSVoucherNo.Text = "Press F1 For Help";
                this.TxtSVoucherNo.Leave += new System.EventHandler(this.TxtSVoucherNo_Leave);
                this.TxtSVoucherNo.Enter += new System.EventHandler(this.TxtSVoucherNo_Enter);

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

                    FlagG = "ADJ";
                    TxtVoucherDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtVoucherDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        IntIncNo = SW.SWGetMaxCodeThree("Tbl_GeneralJournalHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", txtCodeGen.Text, "AccountYear", MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        IntIncNo = SW.SWGetMaxCode1("Tbl_GeneralJournalHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", MdlAuto.StrAccYear);
                    }
                    TxtVoucherNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                   
                    TxtAccountYear.Text = MdlAuto.StrAccYear;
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
                    if (TxtVoucherDate.Text != "")
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy")) == true)
                        {
                            FlagG = "ADJ";
                            txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                            if (MdlAuto.AccSerialNo == 0)
                            {
                                IntIncNo = SW.SWGetMaxCodeThree("Tbl_GeneralJournalHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", txtCodeGen.Text, "AccountYear", MdlAuto.StrAccYear);
                            }
                            else if (MdlAuto.AccSerialNo == 1)
                            {
                                IntIncNo = SW.SWGetMaxCode1("Tbl_GeneralJournalHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", MdlAuto.StrAccYear);
                            }
                            TxtVoucherNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                            //TxtVoucherDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            TxtAccountYear.Text = MdlAuto.StrAccYear;
                            if (Convert.ToDateTime(TxtVoucherDate.Text) > Convert.ToDateTime(SW.SWDateNow().ToString("dd/MM/yyyy")))
                            {
                                MessageBox.Show("Voucher Date Should not be greater than Current date");
                                TxtVoucherDate.Text = "";
                            }
                        }
                        else
                        {
                            TxtVoucherDate.Text = "";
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
                    CodeGennew();
                    StrFlagtype = "Insert";
                    InsertTable(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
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
        private string ChkBYTO()
        {
            string functionReturnValue = null;
            int ByTotal = 0;
            int ToTotal = 0;
            int i = 0;
            ByTotal = 0;
            ToTotal = 0;
            for (i = 0; i <= GrdJournal.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdJournal.Rows[i].Cells[0].Value) == "BY")
                {
                    ByTotal = ByTotal + 1;
                }
                else if (Convert.ToString(GrdJournal.Rows[i].Cells[0].Value) == "TO")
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
        private void InsertTable(string FlagType)
        {
            try
            {
                if (StrAction == "Save")
                {
                    FlagG = "ADJ";
                    txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM");
                    if (MdlAuto.AccSerialNo == 0)
                    {
                        IntIncNo = SW.SWGetMaxCodeThree("Tbl_GeneralJournalHd", "IncNo", "LocationCode", TxtLocationCode.Text, "Codegen", txtCodeGen.Text, "AccountYear", MdlAuto.StrAccYear);
                    }
                    else if (MdlAuto.AccSerialNo == 1)
                    {
                        IntIncNo = SW.SWGetMaxCode1("Tbl_GeneralJournalHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccountYear", MdlAuto.StrAccYear);
                    }
                    TxtVoucherNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                }
                DtData = new DataTable();
                DataTable dt2 = new DataTable();
             
                string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("VocherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ByTo", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Debit", typeof(string)));
                DtData.Columns.Add(new DataColumn("Credit", typeof(string)));
                DtData.Columns.Add(new DataColumn("CostCenter", typeof(string)));
                DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
                for (int i = 0; i < GrdJournal.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["VocherNo"] = Convert.ToString(com);
                    DRow["ByTo"] = Convert.ToString(GrdJournal.Rows[i].Cells[0].Value);
                    DRow["AccountCode"] = Convert.ToString(GrdJournal.Rows[i].Cells[1].Value);
                    DRow["AccountName"] = Convert.ToString(GrdJournal.Rows[i].Cells[2].Value);
                    DRow["Debit"] = Convert.ToString(GrdJournal.Rows[i].Cells[3].Value);
                    DRow["Credit"] = Convert.ToString(GrdJournal.Rows[i].Cells[4].Value);
                    DRow["LocationCode"] = TxtLocationCode.Text;
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                
                DtAllocate1 = DtData4;
                DtAllocate3 = DtData3;

                String Cancel = "";
                if (ChkCancel.Checked == true)
                {
                    Cancel = "1";
                }
                else
                {
                    Cancel = "0";
                }

                dt2 = BL.GeneralJournal(com.ToString(), TxtVoucherDate.Text, TxtAccountYear.Text, TxtVoucherNo.Text.ToString().Substring(0, 5),
                TxtNarration.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                DtAllocate, FlagType, txtCodeGen.Text, FlagG, Cancel, TxtCancelReason.Text, TxtLocationCode.Text,DtAllocate1,DtAllocate3,CmbType.Text);

                FlagByTo = ChkBYTO();

                FlagG = "ADJ";
                DataTable dt1 = new DataTable();
                dt1 = BL.SelectGACTransaction(com.ToString(), FlagG, "Delete");

                int j = 0;
                string CreditAccount = "0";
                string DebitAccount = "0";
                string DebitAccountName = "";
                string CreditAccountName = "";
                if (ChkCancel.Checked == false)
                {
                    for (int i = 0; i <= GrdJournal.Rows.Count - 2; i++)
                    {
                        string ByTo = GrdJournal.Rows[i].Cells[0].Value.ToString();
                        string AccCode = GrdJournal.Rows[i].Cells[1].Value.ToString();
                        string Debit = GrdJournal.Rows[i].Cells[3].Value.ToString();
                        string Credit = GrdJournal.Rows[i].Cells[4].Value.ToString();

                        // For taking the DebitEntry
                        for (j = 0; j <= GrdJournal.Rows.Count - 1; j++)
                        {
                            if (CreditAccount == "0")
                            {
                                if (GrdJournal.Rows[j].Cells[0].Value.ToString() == "TO")
                                {
                                    CreditAccount = GrdJournal.Rows[j].Cells[1].Value.ToString();
                                    CreditAccountName = GrdJournal.Rows[j].Cells[2].Value.ToString();
                                }
                            }
                        }
                        for (j = 0; j <= GrdJournal.RowCount - 1; j++)
                        {
                            if (DebitAccount == "0")
                            {
                                if (Convert.ToString(GrdJournal.Rows[j].Cells[0].Value) == "BY")
                                {
                                    DebitAccount = GrdJournal.Rows[j].Cells[1].Value.ToString();
                                    DebitAccountName = GrdJournal.Rows[j].Cells[2].Value.ToString();
                                }
                            }
                        }
                        if (ByTo == "BY")
                        {
                            dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Debit, CreditAccountName, "", TxtNarration.Text, "ADJ", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "", "", "", "", "Insert", "");
                        }
                        if (ByTo == "TO")
                        {
                            dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, "", AccCode, Credit, DebitAccountName, "", TxtNarration.Text, "ADJ", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "", "", "", "", "Insert", "");
                        }
                    }
                }
                else
                {
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.SelectGACTransaction(com.ToString(), "ADJ", "Delete");
                }
                StrErrorResult = BL.checkErrorinDatatable(dt2);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    string voucherno = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                    MessageBox.Show("" + dt2.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    MessageBox.Show("Your Voucher Number is  " + "" + com.ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    GrdJournal.Rows.Clear();
                    DtData4.Clear();
                    DtData3.Rows.Clear();
                    DTP1.Enabled = true;
                    if (MessageBox.Show("Do you want to Voucher Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView Report2 = new FrmRptView("Reports//GenJournal.rpt", ("({Tbl_GeneralJournalHd.VocherNo} = '") + voucherno + "')", "Bt", "", "", 0, "");
                        Report2.Show();
                    }
                   
                    SW.SetFunctionalrights("Accounts", "General Journal");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                    CodeGen();
                    FillGrid();
                    CmbType.Text = "General";
                   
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
                    String com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                    if (MdlAuto.AccountEditable == 0)
                    {
                        if (ChkMovedBills(com, "GJ") == false)
                        {
                            return;
                        }
                    }
                    else if (MdlAuto.AccountEditable == 1)
                    {
                        if (StrAction == "Update")
                        {
                            if (ChkMovedBills(com, "GJ") == false)
                            {
                                if (PTotalDebit != Convert.ToDouble(txtDebitTotal.Text))
                                {
                                    MessageBox.Show("Total Debit Amount " + MdlAuto.Msgdata, SW.strCompanyName);
                                    return;
                                }

                            }

                        }
                    }
                }

                if (TxtVoucherDate.Text == "")
                {
                    MessageBox.Show("Voucher Date should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                if (InnerGridChk() == false)
                {
                    return;
                }

                if (ChkInnerQtyNew() == false)
                {
                    return;
                }
                if (SW.ValidateForm(this))
                {
                    if (Convert.ToDouble(txtDiffrence.Text) < 0 || Convert.ToDouble(txtDiffrence.Text) > 0)
                    {
                        MessageBox.Show("There is a Difference in Credit And Debit", CompanyName);
                        return;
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "General Journal");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdJournal.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    DTP1.Enabled = true;
                    DtData4.Clear();
                    DtData3.Clear();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                    CodeGen();
                    CmbType.Text = "General";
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
                    case "Vocher":

                        string str = "select distinct a.VocherNo,a.VocherDate from Tbl_GeneralJournalHd a,Tbl_GeneralJournalDt b,Tbl_Location c where a.VocherNo=b.VocherNo and a.LocationCode = c.LocationCode and a.AccountYear='" + MdlAuto.StrAccYear + "' and a.VocherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";
                        
                         if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }
                         if (txtSAccCode.Text != "")
                        {
                            str = str + "and" + " " + "b.AccountCode=" + "'" + txtSAccCode.Text + "'";
                        }

                        SW.SWComSearch(str, "Vocher", "a.VocherNo", "a.VocherDate", this, "Where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "Loct":
                        string str1 = "select distinct a.LocationCode,c.LocationName from Tbl_GeneralJournalHd a,Tbl_GeneralJournalDt b,Tbl_Location c where a.VocherNo=b.VocherNo and a.LocationCode=c.LocationCode and a. AccountYear= '" + MdlAuto.StrAccYear + "' and a.VocherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVoucherNo.Text != "Press F1 For Help")
                        {
                            str1 = str1 + "and" + " " + "a.VocherNo=" + "'" + TxtSVoucherNo.Text + "'";
                        }
                        if (txtSAccCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.AccountCode=" + "'" + txtSAccCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "Loct", "a.LocationCode", "c.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "Account":
                        string str2 = "select distinct b.AccountCode,b.AccountName from Tbl_GeneralJournalHd a,Tbl_GeneralJournalDt b,Tbl_Location c where a.VocherNo=b.VocherNo and a.LocationCode=c.LocationCode and a.AccountYear= '" + MdlAuto.StrAccYear + "' and a.VocherDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtSVoucherNo.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.VocherNo=" + "'" + TxtSVoucherNo.Text + "'";
                        }
                        if (txtSLocationCode.Text != "Press F1 For Help")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + txtSLocationCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "Account", "b.AccountCode", "b.AccountName", this, "where", "Account code", "Account Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;


                    case "ByAccount":
                        SW.SWComSearch("select distinct c.AccCode,c.AccName from Tbl_LedgerMappingHd a join Tbl_LedgerMappingDt b on a.LocationCode=b.LocationAccess join Tbl_Account c on b.AccCode=c.AccCode where c.AccYear='" + MdlAuto.StrAccYear + "' and   isnull(inactivestatus,0)=0  and a.LocationCode='" + TxtLocationCode.Text + "'", "ByAccount", "c.AccCode", "c.AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");   
                    // SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account  where Accyear='" + MdlAuto.StrAccYear + "'", "ByAccount", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                         String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE  B.Inactivate='0' and A.UserName= '" + MdlAuto.StrUserName + "'";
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
                    case "Vocher":
                        TxtSVoucherNo.Text = FrmView.listvar;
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
                         int intCount = DtData3.Rows.Count;
                        intCount = DtData3.Rows.Count;
                    if (intCount > 0)
                    {
                        while (intCount > 0)
                        {
                            if (!string.IsNullOrEmpty(Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value)))
                            {
                                if (DtData3.Rows[intCount - 1][1].ToString() == GrdJournal.CurrentRow.Cells[1].Value.ToString())
                                {
                                    DtData3.Rows.Remove(DtData3.Rows[intCount - 1]);
                                }
                            }

                            intCount -= 1;
                        }
                    }
                        int RowCount = GrdJournal.RowCount;
                        if ((GrdJournal.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdJournal.RowCount;
                            GrdJournal.Rows.Add();
                            GrdJournal.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            GrdJournal.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                            GrdJournal.Rows[RowCount - 1].Cells[3].Selected = true;
                            GrdJournal.CurrentCell = GrdJournal.Rows[RowCount - 1].Cells[3];
                        }
                        else
                        {
                            RowCount = GrdJournal.RowCount;
                            GrdJournal.CurrentRow.Cells[1].Value = FrmView.listvar;
                            GrdJournal.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                            if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "TO")
                            {
                                GrdJournal.CurrentRow.Cells[4].Selected = true;
                                GrdJournal.CurrentCell = GrdJournal.CurrentRow.Cells[4];
                            }
                            else
                            {
                                GrdJournal.CurrentRow.Cells[3].Selected = true;
                                GrdJournal.CurrentCell = GrdJournal.CurrentRow.Cells[3];
                            }

                        }
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        //TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        CodeGen();
                        GrdJournal.Focus();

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

        private void FrmJournal_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
               
                SW.SWGridColor(GrdSJournal);
                SW.SWGridColor(GrdJournal);
                SW.SWGridColor(GrdCostCentre);
                SW.SWGridColor(GrdBills);             

                SW.SWRowHeaderNo(GrdSJournal);
                SW.SWRowHeaderNo(GrdCostCentre);
                SW.SWRowHeaderNo(GrdBills);
                
                StrAction = "Save";
                DTP1.Enabled = true;
                PnlCostCentre.Visible = false;
                FillGrid();
                SW.SetFunctionalrights("Accounts", "General Journal");
                SW.SWFormButtonStatus(this, "Save");
               
                
                DtData4.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CostCenterCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("CostCenterName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData4.Columns.Add(new DataColumn("TotalAmount", typeof(string)));
                DtData4.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SLNo", typeof(int)));
                DtData4.Columns.Add(new DataColumn("Flag", typeof(string)));
                DtData4.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("LocationCode1", typeof(string)));
                DtData4.Columns.Add(new DataColumn("LocationName1", typeof(string)));
                
                DtData3.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Flag", typeof(string)));
                DtData3.Columns.Add(new DataColumn("AccCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("AgainstBills", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BillNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BillDate", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BillAmount", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BalanceAmount", typeof(string)));
                DtData3.Columns.Add(new DataColumn("CheckSelect", typeof(string)));
                DtData3.Columns.Add(new DataColumn("AmountReceived", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Balance", typeof(string)));
                DtData3.Columns.Add(new DataColumn("CrDr", typeof(string)));
                DtData3.Columns.Add(new DataColumn("VoucherNo2", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BillType", typeof(string)));
                DtData3.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData3.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData3.Columns.Add(new DataColumn("DueDays", typeof(int)));

                //SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                CodeGen();
                CmbType.Text = "General";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmJournal_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "General Journal");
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

        private void FrmJournal_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdSJournal_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSJournal.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Accounts", "General Journal");
                        //FrmJournal_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP1.Enabled = false;
                        string Vou = Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value);
                        //TxtVoucherNo.Text = Vou.ToString().Substring(14,7);
                        TxtLocationCode.Text = Convert.ToString(GrdSJournal.CurrentRow.Cells[3].Value);
                        TxtVoucherNo.Text = Vou.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
                        TxtVoucherDate.Text = Convert.ToDateTime(GrdSJournal.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable(Vou, "SelectHd");
                        DisplayDtTable(Vou, "SelectDt");
                        DisplayInnerTable(Vou, "SelectInner");
                        DisplayBillTable(Vou, "Bills");
                        PTotalDebit = Convert.ToDouble(txtDebitTotal.Text);
                        TbJournal.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSJournal.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Accounts", "General Journal");
                        //FrmJournal_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                       // if (SW.ChkReverseData("This Voucher No", "Tbl_BankPaymentBills", "VoucherNo2", Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Payments"))
                        {
                         //   if (SW.ChkReverseData("This Voucher No", "Tbl_CashPaymentBills", "VoucherNo2", Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Payments"))
                            {
                           //     if (SW.ChkReverseData("This Voucher No", "Tbl_BankReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Bank Receipts"))
                                {
                             //       if (SW.ChkReverseData("This Voucher No", "Tbl_CashReceiptInnerBills", "VoucherNo2", Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value), "CheckSelect", "1", "Cash Receipts"))
                                    {
                               //         if (SW.ChkReverseData("This Voucher No", "Tbl_DebitNoteDt1", "VoucherNo", Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value), "", "", "DebitNote"))
                                        {
                                            if (ChkMovedBills(Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value), "ADJ") == false)
                                            {
                                                return;
                                            }
                                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                            {
                                                String StrDeleteErrorResult;
                                                DataTable DeleteDtData = new DataTable();
                                                String LocationCode = Convert.ToString(GrdSJournal.CurrentRow.Cells[3].Value);
                                                DeleteDtData = BL.SelectGeneralJournal(Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value), "Delete", "", "", "", LocationCode, "");

                                                FlagG = "ADJ";
                                                DataTable dt1 = new DataTable();
                                                dt1 = BL.SelectGACTransaction(Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value), FlagG, "Delete");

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

        public void DisplayHeaderTable(string VoucherNo, String Type)
        {
            try
            {
               // string VoucherNo = Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value);
               // String LocationCode = Convert.ToString(GrdSJournal.CurrentRow.Cells[3].Value);
                dt = BL.SelectGeneralJournal(VoucherNo, "SelectHd", "", "", "", TxtLocationCode.Text,"");
                if (dt.Rows.Count > 0)
                {
                    txtCodeGen.Text = dt.Rows[0]["Codegen"].ToString();
                    TxtAccountYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    TxtVoucherDate.Text = Convert.ToDateTime(dt.Rows[0]["VocherDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtNarration.Text = dt.Rows[0]["Narration"].ToString();
                    if (dt.Rows[0]["Cancel"].ToString() == "1")
                    {
                        ChkCancel.Checked = true;
                    }
                    else
                    {
                        ChkCancel.Checked = false;
                    }
                    TxtCancelReason.Text = dt.Rows[0]["CancelReason"].ToString();
                    //TxtLocCode.Text = dt.Rows[0]["CostCentreCode"].ToString();
                    TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    CmbType.Text = Convert.ToString(dt.Rows[0]["Type"]);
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

        public void DisplayDtTable(string SVoucherNo, String Type)
        {
            try
            {
                GrdJournal.Rows.Clear();
                con = SW.SwotConnection();
                con.Open();
                //string SVoucherNo = Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value);
              //  String LocationCode = Convert.ToString(GrdSJournal.CurrentRow.Cells[3].Value);
                dt = BL.SelectGeneralJournal(SVoucherNo, "SelectDt", "", "", "", TxtLocationCode.Text, "");
                if (dt.Rows.Count > 0)
                {
                    GrdJournal.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdJournal.Rows.Add();
                        GrdJournal.Rows[i].Cells[0].Value = dt.Rows[i]["ByTo"].ToString();
                        GrdJournal.Rows[i].Cells[1].Value = dt.Rows[i]["AccountCode"].ToString();
                        GrdJournal.Rows[i].Cells[2].Value = dt.Rows[i]["AccountName"].ToString();
                        GrdJournal.Rows[i].Cells[3].Value = dt.Rows[i]["Debit"].ToString();
                        GrdJournal.Rows[i].Cells[4].Value = dt.Rows[i]["Credit"].ToString();
                        //GrdJournal.Rows[i].Cells[5].Value = dt.Rows[i]["CostCenter"].ToString();
                    }

                    double sum = 0;
                    double sum1 = 0;

                    for (int intk = 0; intk <= GrdJournal.Rows.Count - 1; intk++)
                    {
                        if (Convert.ToString(GrdJournal.Rows[intk].Cells[0].Value) == "BY")
                        {
                            sum = sum + Convert.ToDouble(GrdJournal.Rows[intk].Cells[3].Value);
                        }
                        else if (Convert.ToString(GrdJournal.Rows[intk].Cells[0].Value) == "TO")
                        {
                            sum1 = sum1 + Convert.ToDouble(GrdJournal.Rows[intk].Cells[4].Value);
                        }
                    }
                    txtDebitTotal.Text = sum.ToString();
                    txtCreditTotal.Text = sum1.ToString();
                    txtDiffrence.Text = (Convert.ToDouble(txtDebitTotal.Text) - Convert.ToDouble(txtCreditTotal.Text)).ToString();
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

        public void DisplayInnerTable(string SVoucherNo, String Type)
        {
            GrdCostCentre.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
           // string SVoucherNo = Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value);
          //  String LocationCode = Convert.ToString(GrdSJournal.CurrentRow.Cells[3].Value);
            dt = BL.SelectGeneralJournal(SVoucherNo, "SelectInner", "", "", "", TxtLocationCode.Text, "");
            if (dt.Rows.Count > 0)
            {
                DtData4 = dt;
                //GrdCostCentre.Rows.Clear();
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdCostCentre.Rows.Add();
                   
                //    GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode1"].ToString();
                //    GrdCostCentre.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName1"].ToString();
                //    GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostCenterCode"].ToString();
                //    GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                //    GrdCostCentre.Rows[i].Cells[4].Value = dt.Rows[i]["Amount"].ToString();
                //}
            }
        }


        public void DisplayBillTable(string SVoucherNo,String Type)
        {
            GrdBills.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
           // string SVoucherNo = Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value);
           // String LocationCode = Convert.ToString(GrdSJournal.CurrentRow.Cells[3].Value);
            dt3 = BL.SelectGeneralJournal(SVoucherNo, "Bills", "", "", "", TxtLocationCode.Text, "");
            if (dt3.Rows.Count > 0)
            {
                DtData3 = dt3;
                //GrdCostCentre.Rows.Clear();
                //for (int i = 0; i < dt3.Rows.Count; i++)
                //{
                //    GrdBills.Rows.Add();

                //    GrdBills.Rows[i].Cells[0].Value = dt3.Rows[i]["AgainstBills"].ToString();
                //    GrdBills.Rows[i].Cells[1].Value = dt3.Rows[i]["BillNo"].ToString();
                //    GrdBills.Rows[i].Cells[2].Value = Convert.ToDateTime(dt3.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                //    GrdBills.Rows[i].Cells[3].Value = dt3.Rows[i]["BillAmount"].ToString();
                //}
            }
        }


        private void FillGrid()
        {
            try
            {
                GrdSJournal.Rows.Clear();
                dt = BL.SelectGeneralJournal("", "FillGrid", MdlAuto.StrAccYear, "", "", "","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSJournal.Rows.Add();
                        GrdSJournal.Rows[i].Cells[0].Value = dt.Rows[i]["VocherNo"].ToString();
                        GrdSJournal.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VocherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSJournal.Rows[i].Cells[2].Value = dt.Rows[i]["Amount"].ToString();
                        GrdSJournal.Rows[i].Cells[3].Value = dt.Rows[i]["LocationCode"].ToString();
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
                GrdSJournal.Rows.Clear();
                dt = BL.SelectGeneralJournal("", "FillGrid1", MdlAuto.StrAccYear, "", "", "","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSJournal.Rows.Add();
                        GrdSJournal.Rows[i].Cells[0].Value = dt.Rows[i]["VocherNo"].ToString();
                        GrdSJournal.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VocherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSJournal.Rows[i].Cells[2].Value = dt.Rows[i]["Amount"].ToString();
                        GrdSJournal.Rows[i].Cells[3].Value = dt.Rows[i]["LocationCode"].ToString();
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

        private void TbJournal_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbJournal.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    FillGrid1();
                    SW.SetFunctionalrights("Accounts", "General Journal");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    //TxtTo.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    //}
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    Watermark();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SWCntrlsClear(this);
                        GrdJournal.Rows.Clear();
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSVoucherNo.Clear();
                txtSLocationCode.Clear();
                txtSLocationName.Clear();
                txtSAccName.Clear();
                txtSAccCode.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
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

        private void TxtSVoucherNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Vocher");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                      
                    }
                }
                else if (e.KeyCode == Keys.Back)
                {
                    TxtSVoucherNo.Clear();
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

        private void TxtSVoucherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar !=(int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Vocher");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtSVoucherNo.Clear();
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

        private void TxtSVoucherNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSVoucherNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtSVoucherNo.Text == "Press F1 For Help")
                {
                    TxtSVoucherNo.Text = "";
                    TxtSVoucherNo.ForeColor = Color.Black;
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

        private void TxtSVoucherNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtSVoucherNo.Text.Length == 0)
                {
                    TxtSVoucherNo.Text = "Press F1 For Help";
                    TxtSVoucherNo.ForeColor = Color.LightGray;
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

        private void GrdSJournal_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSJournal);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSJournal_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSJournal);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSVoucherNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Vocher");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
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

        private void GrdJournal_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "TO")
                {
                    if (Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value) != "")
                    {
                        GrdJournal.CurrentRow.Cells[3].ReadOnly = true;
                        GrdJournal.CurrentRow.Cells[4].ReadOnly = false;
                    }
                    else
                    {
                        GrdJournal.CurrentRow.Cells[3].ReadOnly = true;
                        GrdJournal.CurrentRow.Cells[4].ReadOnly = true;
                    }
                }
                else if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                {
                    if (Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value) != "")
                    {
                        GrdJournal.CurrentRow.Cells[3].ReadOnly = false;
                        GrdJournal.CurrentRow.Cells[4].ReadOnly = true;
                    }
                    else
                    {
                        GrdJournal.CurrentRow.Cells[3].ReadOnly = true;
                        GrdJournal.CurrentRow.Cells[4].ReadOnly = true;
                    }
                }
                if (GrdJournal.CurrentCell.ColumnIndex == 1)
                {
                    if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                    {
                        LblGrdF1Help.Visible = true;
                    }
                }
                else
                {
                    LblGrdF1Help.Visible = false;
                }
                LblRowInsert.Visible = true;
                if (GrdJournal.RowCount > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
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


        private string ByToExist()
        {
            string functionReturnValue = "false";
            string ActRowByTo = "";
            string PrvRowByTO = "";
            string SpByTo = "";
            if (GrdJournal.Rows.Count > 2)
            {
                int intRow = Convert.ToInt32(GrdJournal.CurrentRow.Index) - 1;
                if (intRow >= 0)
                {
                    PrvRowByTO = GrdJournal.Rows[intRow].Cells[0].Value.ToString();


                    ActRowByTo = GrdJournal.CurrentRow.Cells[0].Value.ToString();
                    if (PrvRowByTO != ActRowByTo)
                    {
                        for (int i = 0; i < GrdJournal.Rows.Count - 1; i++)
                        {
                            if ((i != GrdJournal.CurrentRow.Index) && (GrdJournal.Rows.Count > 3))
                            {
                                SpByTo = GrdJournal.Rows[i].Cells[0].Value.ToString();
                                if (ActRowByTo == SpByTo)
                                {
                                    functionReturnValue = "true";
                                    break;
                                }
                            }
                        }
                    }
                }
            }
            return functionReturnValue;
        }

        private void GrdJournal_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "TO")
                {
                    if (Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value) != "")
                    {
                        GrdJournal.CurrentRow.Cells[3].ReadOnly = true;
                        GrdJournal.CurrentRow.Cells[4].ReadOnly = false;
                    }
                    else
                    {
                        GrdJournal.CurrentRow.Cells[3].ReadOnly = true;
                        GrdJournal.CurrentRow.Cells[4].ReadOnly = true;
                    }
                }
                else if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                {
                    if (Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value) != "")
                    {
                        GrdJournal.CurrentRow.Cells[3].ReadOnly = false;
                        GrdJournal.CurrentRow.Cells[4].ReadOnly = true;
                    }
                    else
                    {
                        GrdJournal.CurrentRow.Cells[3].ReadOnly = true;
                        GrdJournal.CurrentRow.Cells[4].ReadOnly = true;
                    }
                }
                double sum = 0;
                double sum1 = 0;
                if (GrdJournal.CurrentCell.ColumnIndex == 3 || GrdJournal.CurrentCell.ColumnIndex == 4)
                {
                    for (int intk = 0; intk <= GrdJournal.Rows.Count - 1; intk++)
                    {
                        if (Convert.ToString(GrdJournal.Rows[intk].Cells[0].Value) == "BY")
                        {
                            sum = sum + Convert.ToDouble(GrdJournal.Rows[intk].Cells[3].Value);
                        }
                        else if (Convert.ToString(GrdJournal.Rows[intk].Cells[0].Value) == "TO")
                        {
                            sum1 = sum1 + Convert.ToDouble(GrdJournal.Rows[intk].Cells[4].Value);
                        }
                    }
                    txtDebitTotal.Text = sum.ToString();
                    txtCreditTotal.Text = sum1.ToString();
                    txtDiffrence.Text = (Convert.ToDouble(txtDebitTotal.Text) - Convert.ToDouble(txtCreditTotal.Text)).ToString();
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

        private void GrdJournal_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdJournal, 0, 13);
                }


                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdJournal);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdJournal.Rows.Insert(GrdJournal.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdJournal);

                if (GrdJournal.CurrentCell.Value != null)
                {
                    if (GrdJournal.CurrentCell.ColumnIndex == 0)
                    {
                        if (GrdJournal.CurrentRow.Cells[0].Value != null)
                        {
                            if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "B ")
                            {
                                GrdJournal.CurrentRow.Cells[0].Value = "BY";
                            }
                        }
                    }
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdJournal.CurrentRow.Cells[0].Value != null)
                    {
                        if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) != "")
                        {
                            Callsearch("ByAccount");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                            FrmV.ShowDialog(this);
                            //GrdAccount.CurrentRow.Cells[3].ReadOnly = false;
                        }
                    }
                }

                if (GrdJournal.Rows[0].Cells[0].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdJournal.Rows[0].Cells[0].Value)))
                    {
                if (Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value) != "" && 
                    ((GrdJournal.CurrentCell.ColumnIndex == 4 && Convert.ToDouble(GrdJournal.CurrentRow.Cells[3].Value) > 0) ||
                    (GrdJournal.CurrentCell.ColumnIndex == 4 && Convert.ToDouble(GrdJournal.CurrentRow.Cells[4].Value) > 0) )
                    && e.KeyCode == Keys.Enter)
                {
                    String CostCenterApplicable, Expense;
                    CostCenterApplicable = SW.SWGet_NameTwo("CostCentreApplicable", "tbl_account", "AccCode", Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);
                    if (CostCenterApplicable == "YES")
                    {
                        Expense = SW.SWGet_NameTwo("MainGroup", "tbl_account", "AccCode", Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);
                        GrpMain.Visible = false;
                        GrpBills.Visible = false;
                        PnlCostCentre.Visible = true;
                        PnlCostCentre.BringToFront();

                        if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                        {
                            txtCostCenterAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[3].Value);
                        }
                        else
                        {

                            txtCostCenterAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[4].Value);
                        }
                        if (DtData4.Rows.Count > 0)
                        {
                            GrdCostCentre.Rows.Clear();

                            // string com = txtCodeGen.Text + TxtLocationCode.Text + "-" + TxtVoucherNo.Text;// +"/" + TxtAccountYear.Text;
                            string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                            int row = 0;

                            txtFlag.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);
                            txtAccCode.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);

                            for (int i = 0; i < DtData4.Rows.Count; i++)
                            {

                                if ((DtData4.Rows[i]["VoucherNo"].ToString() == com.ToString()) & (DtData4.Rows[i]["Flag"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value)) & (DtData4.Rows[i]["AccCode"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value)))
                                {

                                    GrdCostCentre.Rows.Add();

                                    GrdCostCentre.Rows[row].Cells[0].Value = DtData4.Rows[i]["LocationCode1"].ToString();
                                    GrdCostCentre.Rows[row].Cells[1].Value = DtData4.Rows[i]["LocationName1"].ToString();
                                    GrdCostCentre.Rows[row].Cells[2].Value = DtData4.Rows[i]["CostcenterCode"].ToString();
                                    GrdCostCentre.Rows[row].Cells[3].Value = DtData4.Rows[i]["CostCenterName"].ToString();
                                    GrdCostCentre.Rows[row].Cells[4].Value = DtData4.Rows[i]["Amount"].ToString();
                                    row += 1;
                                }


                            }
                            if (row == 0)
                            {
                                dt = BL.SelectGeneralJournal(TxtVoucherNo.Text, "CostCenter", "", "", "", TxtLocationCode.Text, Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value));
                                GrdCostCentre.Rows.Clear();
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        GrdCostCentre.Rows.Add();

                                        GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                        GrdCostCentre.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                        GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                                        GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

                                    }
                                }
                            }
                        }
                        else
                        {
                            dt = BL.SelectGeneralJournal(TxtVoucherNo.Text, "CostCenter", "", "", "", TxtLocationCode.Text, Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value));
                            GrdCostCentre.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdCostCentre.Rows.Add();

                                    GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                    GrdCostCentre.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                    GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                                    GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                    GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

                                }
                            }
                        }
                    }

                    else
                    {



                        if (Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value) != "")// && Convert.ToDouble(GrdBankPayment.CurrentRow.Cells[3].Value) > 0)
                        {
                            String dtbillref = SW.SWGet_NameTwo("billreference", "tbl_account", "AccCode", Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);

                            if (dtbillref == "YES")
                            {
                                GrpMain.Visible = false;
                                PnlCostCentre.Visible = false;
                                GrpBills.Visible = true;
                                int intBillCount = 0;
                                if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                                {
                                    txtAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[3].Value);
                                }
                                else
                                {

                                    txtAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[4].Value);
                                }
                                txtBillsFalg.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);
                                txtBilssAcc.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);
                                if (DtData3.Rows.Count > 0)
                                {
                                    GrdBills.Rows.Clear();

                                    //string com = txtCodeGen.Text + TxtLocationCode.Text + "-" + TxtVoucherNo.Text;// +"/" + TxtAccountYear.Text;
                                    string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                                    int row = 0;

                                    txtBillsFalg.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);
                                    txtBilssAcc.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);

                                    for (int i = 0; i < DtData3.Rows.Count; i++)
                                    {

                                        if ((DtData3.Rows[i]["VoucherNo"].ToString() == com.ToString()) & (DtData3.Rows[i]["Flag"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value)) & (DtData3.Rows[i]["AccCode"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value)))
                                        {

                                            GrdBills.Rows.Add();

                                            GrdBills.Rows[intBillCount].Cells[0].Value = "Against Ref.";
                                            GrdBills.Rows[intBillCount].Cells[1].Value = DtData3.Rows[i]["BillNo"].ToString();
                                            GrdBills.Rows[intBillCount].Cells[2].Value = Convert.ToDateTime(DtData3.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                            GrdBills.Rows[intBillCount].Cells[3].Value = DtData3.Rows[i]["BillAmount"].ToString();
                                            GrdBills.Rows[intBillCount].Cells[4].Value = DtData3.Rows[i]["BalanceAmount"].ToString();

                                            GrdBills.Rows[intBillCount].Cells[5].Value = Convert.ToInt16(DtData3.Rows[i]["CheckSelect"].ToString());
                                            GrdBills.Rows[intBillCount].Cells[6].Value = DtData3.Rows[i]["AmountReceived"].ToString();
                                            GrdBills.Rows[intBillCount].Cells[7].Value = DtData3.Rows[i]["Balance"].ToString();
                                            GrdBills.Rows[intBillCount].Cells[8].Value = DtData3.Rows[i]["CrDr"].ToString();
                                            GrdBills.Rows[intBillCount].Cells[9].Value = DtData3.Rows[i]["VoucherNo2"].ToString();
                                            GrdBills.Rows[intBillCount].Cells[10].Value = DtData3.Rows[i]["BillType"].ToString();
                                            GrdBills.Rows[intBillCount].Cells[11].Value = DtData3.Rows[i]["DueDays"].ToString();
                                            intBillCount = intBillCount + 1;
                                        }


                                    }
                                    if (GrdBills.Rows.Count <= 1)
                                    {
                                        //GrdBills.Rows.Clear();
                                        dt = BL.SelectGeneralJournal(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "BalanceBills", "", "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(),TxtVoucherDate.Text);
                                        if (dt.Rows.Count > 0)
                                        {
                                            for (int i = 0; i < dt.Rows.Count; i++)
                                            {
                                                GrdBills.Rows.Add();
                                                GrdBills.Rows[i].Cells[0].Value = "Against Ref.";
                                                GrdBills.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                                GrdBills.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                                GrdBills.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                                GrdBills.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                                GrdBills.Rows[i].Cells[8].Value = dt.Rows[i]["CrDr"].ToString();
                                                GrdBills.Rows[i].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();
                                                DataTable BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(), "", "");
                                                if (BillType.Rows.Count > 0)
                                                {
                                                    GrdBills.Rows[i].Cells[10].Value = BillType.Rows[0]["BillType"].ToString();
                                                }
                                                GrdBills.Rows[i].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                            }

                                        }
                                        else
                                        {
                                            GrdBills.Rows.Clear();
                                            GrdBills.Rows.Add();
                                            GrdBills.Rows[0].Cells[0].Value = "New Ref.";
                                            GrdBills.Rows[0].Cells[1].Value = "Advance";
                                            GrdBills.Rows[0].Cells[2].Value = "";
                                            GrdBills.Rows[0].Cells[3].Value = "0.00";
                                            GrdBills.Rows[0].Cells[4].Value = "0.00";
                                            GrdBills.Rows[0].Cells[6].Value = "0.00";
                                            GrdBills.Rows[0].Cells[7].Value = "0.00";
                                            GrdBills.Rows[0].Cells[8].Value = "Debit";
                                            GrdBills.Rows[0].Cells[9].Value = "";
                                        }
                                    }

                                    dt.Rows.Clear();
                                    dt = BL.SelectGenJournalPendingBill(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text.Trim(), "GenJournalPendingBills", TxtAccountYear.Text, GrdJournal.CurrentRow.Cells[1].Value.ToString(), TxtLocationCode.Text,TxtVoucherDate.Text,DtData3);
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            GrdBills.Rows.Add();
                                            GrdBills.Rows[intBillCount].Cells[0].Value = "Against Ref.";
                                            GrdBills.Rows[intBillCount].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                            if (dt.Rows[i]["BillDate"].ToString() != "")
                                            {
                                                GrdBills.Rows[intBillCount].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                            }
                                            GrdBills.Rows[intBillCount].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                            GrdBills.Rows[intBillCount].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                            GrdBills.Rows[intBillCount].Cells[8].Value = dt.Rows[i]["CrDr"].ToString();
                                            GrdBills.Rows[intBillCount].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();
                                            DataTable BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(), "", "");
                                            if (BillType.Rows.Count > 0)
                                            {
                                                GrdBills.Rows[i].Cells[10].Value = BillType.Rows[0]["BillType"].ToString();
                                            }
                                            GrdBills.Rows[intBillCount].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                            intBillCount = intBillCount + 1;
                                            LockColumn(intBillCount);
                                        }

                                    }

                                }
                                else
                                {


                                    GrdBills.Rows.Clear();
                                    dt = BL.SelectGeneralJournal(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "BalanceBills", "", "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(), TxtVoucherDate.Text);
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            GrdBills.Rows.Add();
                                            GrdBills.Rows[i].Cells[0].Value = "Against Ref.";
                                            GrdBills.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                            GrdBills.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                            GrdBills.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                            GrdBills.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                            GrdBills.Rows[i].Cells[8].Value = dt.Rows[i]["CrDr"].ToString();
                                            GrdBills.Rows[i].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();
                                            DataTable BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(), "", "");
                                            if (BillType.Rows.Count > 0)
                                            {
                                                GrdBills.Rows[i].Cells[10].Value = BillType.Rows[0]["BillType"].ToString();
                                            }
                                            GrdBills.Rows[i].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                        }

                                    }
                                    else
                                    {
                                        GrdBills.Rows.Clear();
                                        GrdBills.Rows.Add();
                                        GrdBills.Rows[0].Cells[0].Value = "New Ref.";
                                        GrdBills.Rows[0].Cells[1].Value = "Advance";
                                        GrdBills.Rows[0].Cells[2].Value = "";
                                        GrdBills.Rows[0].Cells[3].Value = "0.00";
                                        GrdBills.Rows[0].Cells[4].Value = "0.00";
                                        GrdBills.Rows[0].Cells[6].Value = "0.00";
                                        GrdBills.Rows[0].Cells[7].Value = "0.00";
                                        GrdBills.Rows[0].Cells[8].Value = "Debit";
                                        GrdBills.Rows[0].Cells[9].Value = "";
                                    }
                                }
                            }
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

        private void GrdJournal_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdJournal);
        }

        private void GrdJournal_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex != -1)
            {
                if (e.ColumnIndex == 0 && GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                {
                    string a = "acdefghijklmnopqrsuvwxyz";
                    string b = a.ToUpper();
                    Regex objAlphaPattern = new Regex(a);
                    Regex objAlphaPattern1 = new Regex(b);

                    if (objAlphaPattern.IsMatch(GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                    {
                        GrdJournal.Columns[e.ColumnIndex].Selected = false;
                        GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                    }
                    else
                    {
                        string asad = Convert.ToString(GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                        string coval = Convert.ToString(GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                        if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                        {
                            Double TotalDebit = 0.00, TotalCredit = 0.00;
                            for (int i = 1; i < GrdJournal.RowCount - 1; i++)
                            {
                                TotalDebit = TotalDebit + Convert.ToDouble(GrdJournal.Rows[i].Cells[3].Value);
                                TotalCredit = TotalCredit + Convert.ToDouble(GrdJournal.Rows[i].Cells[4].Value);
                            }
                            GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                            GrdJournal.Rows[e.RowIndex].Cells[3].Value = "0.00";
                            GrdJournal.Rows[e.RowIndex].Cells[4].Value = "0.00";
                            if (GrdJournal.Rows[e.RowIndex].Cells[1].Value != "")
                            {
                                GrdJournal.Rows[e.RowIndex].Cells[1].Value = "";
                                GrdJournal.Rows[e.RowIndex].Cells[2].Value = "";
                                GrdJournal.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                GrdJournal.Rows[e.RowIndex].Cells[4].Value = "0.00";
                            }
                        }
                        else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                        {
                            Double TotalDebit = 0.00, TotalCredit = 0.00;
                            for (int i = 0; i < GrdJournal.RowCount - 2; i++)
                            {
                                TotalDebit = TotalDebit + Convert.ToDouble(GrdJournal.Rows[i].Cells[3].Value);
                                TotalCredit = TotalCredit + Convert.ToDouble(GrdJournal.Rows[i].Cells[4].Value);
                            }
                            GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                            GrdJournal.Rows[e.RowIndex].Cells[4].Value = "0.00";
                            GrdJournal.Rows[e.RowIndex].Cells[3].Value = "0.00";
                            if (GrdJournal.Rows[e.RowIndex].Cells[1].Value != "")
                            {
                                GrdJournal.Rows[e.RowIndex].Cells[1].Value = "";
                                GrdJournal.Rows[e.RowIndex].Cells[2].Value = "";
                                GrdJournal.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                GrdJournal.Rows[e.RowIndex].Cells[4].Value = "0.00";
                            }

                        }
                    }
                }
            }
        }

        private void GrdJournal_Validated(object sender, EventArgs e)
        {
            try
            {
                double sum = 0;
                double sum1 = 0;
                if (GrdJournal.CurrentCell.ColumnIndex == 3 || GrdJournal.CurrentCell.ColumnIndex == 4)
                {
                    for (int intk = 0; intk <= GrdJournal.Rows.Count - 1; intk++)
                    {
                        if (Convert.ToString(GrdJournal.Rows[intk].Cells[0].Value) == "BY")
                        {
                            sum = sum + Convert.ToDouble(GrdJournal.Rows[intk].Cells[3].Value);
                        }
                        else if (Convert.ToString(GrdJournal.Rows[intk].Cells[0].Value) == "TO")
                        {
                            sum1 = sum1 + Convert.ToDouble(GrdJournal.Rows[intk].Cells[4].Value);
                        }
                    }
                    txtDebitTotal.Text = sum.ToString();
                    txtCreditTotal.Text = sum1.ToString();
                    txtDiffrence.Text = (Convert.ToDouble(txtDebitTotal.Text) - Convert.ToDouble(txtCreditTotal.Text)).ToString();
                    if (Convert.ToDouble(sum) == Convert.ToDouble(sum1))
                    {

                    }
                    else
                    {
                        MessageBox.Show("Debit Note Greater Then Credit", SW.strCompanyName);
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

        private void TxtVoucherDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGennew();
                    string strmaxdate = "";
                    if (TxtVoucherDate.Text != "")
                    {
                        strmaxdate = SW.SWGetMaxDate("Tbl_GeneralJournalHd", "VocherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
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
                if (TxtVoucherDate.Text != "")
                {
                    strmaxdate = SW.SWGetMaxDate("Tbl_GeneralJournalHd", "VocherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
                    if (strmaxdate.ToString() != "")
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

        private void FrmJournal_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Journal", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Journal", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void GrdJournal_CellValidating(object sender, DataGridViewCellValidatingEventArgs e)
        {
            if (GrdJournal.CurrentCell.ColumnIndex == 0)
            {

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

        private void TxtCostCentreCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CostCentre");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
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

        private void TxtCostCentreCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CostCentre");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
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

        private void TxtCostCentreCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostCenter");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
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

        private void TxtCostCentreCode_Enter(object sender, EventArgs e)
        {
            LblCostHelp.Visible = true;
        }

        private void TxtCostCentreCode_Leave(object sender, EventArgs e)
        {
            LblCostHelp.Visible = false;
            CodeGen();
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                    FrmV.ShowDialog(this);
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblCostHelp.Visible = true;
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblCostHelp.Visible = false;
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                            CodeGen();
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        CodeGen();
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

        private void GrdJournal_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            #region OldCode

            /*

            //if (BtnSubmit.Text == "&Update")
            //{
                if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) != "" && GrdJournal.CurrentCell.ColumnIndex == 5)
                {
                    GrpMain.Visible = false;
                    GrpBills.Visible = false;
                    PnlCostCentre.Visible = true;
                    PnlCostCentre.BringToFront();

                    if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                    {
                        txtCostCenterAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[3].Value);
                    }
                    else
                    {

                        txtCostCenterAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[4].Value);
                    }
                    if (DtData4.Rows.Count > 0)
                    {
                        GrdCostCentre.Rows.Clear();

                        // string com = txtCodeGen.Text + TxtLocationCode.Text + "-" + TxtVoucherNo.Text;// +"/" + TxtAccountYear.Text;
                        string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                        int row = 0;

                        txtFlag.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);
                        txtAccCode.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);

                        for (int i = 0; i < DtData4.Rows.Count; i++)
                        {

                            if ((DtData4.Rows[i]["VoucherNo"].ToString() == com.ToString()) & (DtData4.Rows[i]["Flag"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value)) & (DtData4.Rows[i]["AccCode"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value)))
                            {

                                GrdCostCentre.Rows.Add();

                                GrdCostCentre.Rows[row].Cells[0].Value = DtData4.Rows[i]["LocationCode1"].ToString();
                                GrdCostCentre.Rows[row].Cells[1].Value = DtData4.Rows[i]["LocationName1"].ToString();
                                GrdCostCentre.Rows[row].Cells[2].Value = DtData4.Rows[i]["CostcenterCode"].ToString();
                                GrdCostCentre.Rows[row].Cells[3].Value = DtData4.Rows[i]["CostCenterName"].ToString();
                                GrdCostCentre.Rows[row].Cells[4].Value = DtData4.Rows[i]["Amount"].ToString();
                                row += 1;
                            }


                        }
                        if (row == 0)
                        {
                            dt = BL.SelectGeneralJournal(TxtVoucherNo.Text, "CostCenter", "", "", "", TxtLocationCode.Text,"");
                            GrdCostCentre.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdCostCentre.Rows.Add();

                                    GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                    GrdCostCentre.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                    GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                                    GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                    GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

                                }
                            }
                        }
                    }
                    else
                    {
                        dt = BL.SelectGeneralJournal(TxtVoucherNo.Text, "CostCenter", "", "", "", TxtLocationCode.Text,"");
                        GrdCostCentre.Rows.Clear();
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdCostCentre.Rows.Add();

                                GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                GrdCostCentre.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                                GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

                            }
                        }
                    }
                }

                if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) != "" && GrdJournal.CurrentCell.ColumnIndex == 6)
                {
                    GrpMain.Visible = false;
                    PnlCostCentre.Visible = false;
                    GrpBills.Visible = true;

                    if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                    {
                        txtAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[3].Value);
                    }
                    else
                    {

                        txtAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[4].Value);
                    }
                    txtBillsFalg.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);
                    txtBilssAcc.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);
                    if (DtData3.Rows.Count > 0)
                    {
                        GrdBills.Rows.Clear();

                        //string com = txtCodeGen.Text + TxtLocationCode.Text + "-" + TxtVoucherNo.Text;// +"/" + TxtAccountYear.Text;
                        string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                        int row = 0;

                        txtBillsFalg.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);
                        txtBilssAcc.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);

                        for (int i = 0; i < DtData3.Rows.Count; i++)
                        {

                            if ((DtData3.Rows[i]["VoucherNo"].ToString() == com.ToString()) & (DtData3.Rows[i]["Flag"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value)) & (DtData3.Rows[i]["AccCode"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value)))
                            {

                                GrdBills.Rows.Add();

                                GrdBills.Rows[i].Cells[0].Value = "Against Ref.";
                                GrdBills.Rows[i].Cells[1].Value = DtData3.Rows[i]["BillNo"].ToString();
                                GrdBills.Rows[i].Cells[2].Value = Convert.ToDateTime(DtData3.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                GrdBills.Rows[i].Cells[3].Value = DtData3.Rows[i]["BillAmount"].ToString();
                                GrdBills.Rows[i].Cells[4].Value = DtData3.Rows[i]["BalanceAmount"].ToString();
                                
                                GrdBills.Rows[i].Cells[5].Value = Convert.ToInt16(DtData3.Rows[i]["CheckSelect"].ToString());
                                GrdBills.Rows[i].Cells[6].Value = DtData3.Rows[i]["AdjAmount"].ToString();
                                GrdBills.Rows[i].Cells[7].Value = DtData3.Rows[i]["Balance"].ToString();
                                GrdBills.Rows[i].Cells[8].Value = DtData3.Rows[i]["CrDr"].ToString();
                                GrdBills.Rows[i].Cells[9].Value = DtData3.Rows[i]["VoucherNo2"].ToString();
                                row += 1;
                            }


                        }
                        if (row == 0)
                        {
                            GrdBills.Rows.Clear();
                            dt = BL.SelectGeneralJournal(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "BalanceBills", "", "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(),"");
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdBills.Rows.Add();
                                    GrdBills.Rows[i].Cells[0].Value = "Against Ref.";
                                    GrdBills.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                    GrdBills.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdBills.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                    GrdBills.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                    GrdBills.Rows[i].Cells[8].Value = dt.Rows[i]["CrDr"].ToString();
                                    GrdBills.Rows[i].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();
                                }

                            }
                            else
                            {
                                GrdBills.Rows.Clear();
                                GrdBills.Rows.Add();
                                GrdBills.Rows[0].Cells[0].Value = "New Ref.";
                                GrdBills.Rows[0].Cells[1].Value = "Advance";
                                GrdBills.Rows[0].Cells[2].Value = "";
                                GrdBills.Rows[0].Cells[3].Value = "0.00";
                                GrdBills.Rows[0].Cells[4].Value = "0.00";
                                GrdBills.Rows[0].Cells[6].Value = "0.00";
                                GrdBills.Rows[0].Cells[7].Value = "0.00";
                                GrdBills.Rows[0].Cells[8].Value = "Debit";
                                GrdBills.Rows[0].Cells[9].Value = "";
                            }
                        }
                    }
                    else
                    {
                       

                        GrdBills.Rows.Clear();
                        dt = BL.SelectGeneralJournal(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "BalanceBills", "", "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(),"");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdBills.Rows.Add();
                                GrdBills.Rows[i].Cells[0].Value = "Against Ref.";
                                GrdBills.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                GrdBills.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                GrdBills.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                GrdBills.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                GrdBills.Rows[i].Cells[8].Value = dt.Rows[i]["CrDr"].ToString();
                                GrdBills.Rows[i].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();
                            }

                        }
                        else
                        {
                            GrdBills.Rows.Clear();
                            GrdBills.Rows.Add();
                            GrdBills.Rows[0].Cells[0].Value = "New Ref.";
                            GrdBills.Rows[0].Cells[1].Value = "Advance";
                            GrdBills.Rows[0].Cells[2].Value = "";
                            GrdBills.Rows[0].Cells[3].Value = "0.00";
                            GrdBills.Rows[0].Cells[4].Value = "0.00";
                            GrdBills.Rows[0].Cells[6].Value = "0.00";
                            GrdBills.Rows[0].Cells[7].Value = "0.00";
                            GrdBills.Rows[0].Cells[8].Value = "Debit";
                            GrdBills.Rows[0].Cells[9].Value = "";
                        }
                    }
                }

            //}
            //else
            //{
            //    if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) != "" && GrdJournal.CurrentCell.ColumnIndex == 5)
            //    {
            //        GrpBills.Visible = false;
            //        PnlCostCentre.Visible = true;
            //        PnlCostCentre.BringToFront();
            //        if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
            //        {
            //            txtCostCenterAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[3].Value);
            //        }
            //        else
            //        {

            //            txtCostCenterAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[4].Value);
            //        }
            //        txtFlag.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);
            //        txtAccCode.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);

            //        dt = BL.SelectGeneralJournal(TxtVoucherNo.Text, "CostCenter", "", "", "", TxtLocationCode.Text);
            //        GrdCostCentre.Rows.Clear();
            //        if (dt.Rows.Count > 0)
            //        {
            //            for (int i = 0; i < dt.Rows.Count; i++)
            //            {
            //                GrdCostCentre.Rows.Add();

            //                GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
            //                GrdCostCentre.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
            //                GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
            //                GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
            //                GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

            //            }
            //        }
            //    }




                //if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) != "" && GrdJournal.CurrentCell.ColumnIndex == 6)
                //{

                //    GrpMain.Visible = false;
                //    PnlCostCentre.Visible = false;
                //    GrpBills.Visible = true;
                //    GrpBills.BringToFront();
                //    GrdBills.Rows.Clear();
                //    GrdBills.Focus();
                //    if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                //    {
                //        txtAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[3].Value);
                //    }
                //    else
                //    {

                //        txtAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[4].Value);
                //    }
                //    txtBillsFalg.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);
                //    txtBilssAcc.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);


                //}
            //}
             * */
#endregion
        }
        

        private void GrdCostCentre_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {


            double dblTotal = 0;


            for (int i = 0; i < GrdCostCentre.Rows.Count; i++)
            {
                if (GrdCostCentre.Rows[i].Cells[2].Value != null)
                {

                    dblTotal = dblTotal + (Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value));

                }
            }

            txtCostTotal.Text = (dblTotal).ToString();
        }

        private void GrdCostCentre_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            double dblTotal = 0;


            for (int i = 0; i < GrdCostCentre.Rows.Count; i++)
            {
                if (GrdCostCentre.Rows[i].Cells[2].Value != null)
                {

                    dblTotal = dblTotal + (Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value));

                }
            }

            txtCostTotal.Text = (dblTotal).ToString();
           
        }

        private void GrdCostCentre_Validated(object sender, EventArgs e)
        {
            double dblTotal = 0.00;


            for (int i = 0; i < GrdCostCentre.Rows.Count; i++)
            {
                if (GrdCostCentre.Rows[i].Cells[2].Value != null)
                {

                    dblTotal = dblTotal + (Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value));

                }
            }

            txtCostTotal.Text = (dblTotal).ToString();
        }

        private void btnCostOk_Click(object sender, EventArgs e)
        {

            try
            {

                string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                string Flag = Convert.ToString(txtFlag.Text);
                string AccCode = Convert.ToString(txtAccCode.Text);

                double CostAmount = 0.00,JournalAmount=0.00;
                String cost = "", Journal = "";
                Journal = txtCostCenterAmount.Text;
                JournalAmount = Convert.ToDouble(Journal);
                 
                for (int i = 0; i < GrdCostCentre.RowCount - 1; i++)
                {
                    CostAmount = CostAmount+ Convert.ToDouble(GrdCostCentre.Rows[i].Cells[4].Value);
                }

                if (JournalAmount != CostAmount)
                {
                    MessageBox.Show("Journal Amount and Costcenter Amount Mismatched");
                    return;
                }



                InnerDataDel(DtData4);

                DataRow DRow1 = null;
                for (int i = 0; i < GrdCostCentre.RowCount - 1; i++)
                {
                    DRow1 = DtData4.NewRow();
                    
                    DRow1["VoucherNo"] = Convert.ToString(com);
                    DRow1["LocationCode1"] = Convert.ToString(GrdCostCentre.Rows[i].Cells[0].Value);
                    DRow1["LocationName1"] = Convert.ToString(GrdCostCentre.Rows[i].Cells[1].Value);
                    DRow1["CostCenterCode"] = Convert.ToString(GrdCostCentre.Rows[i].Cells[2].Value);
                    DRow1["CostCenterName"] = Convert.ToString(GrdCostCentre.Rows[i].Cells[3].Value);
                    DRow1["Amount"] = Convert.ToString(GrdCostCentre.Rows[i].Cells[4].Value);
                   // DRow1["TotalAmount"] = Convert.ToString(txtCostTotal.Text);
                    DRow1["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                    DRow1["SLNo"] = Convert.ToInt32(i + 1);
                    DRow1["Flag"] = GrdJournal.CurrentRow.Cells[0].Value.ToString();
                    DRow1["AccCode"] = GrdJournal.CurrentRow.Cells[1].Value.ToString(); 

                    DtData4.Rows.Add(DRow1);
                    DtAllocate1 = DtData4;
                }


                //txtAccCode.Text = "";
                //txtFlag.Text = "";

                 PnlCostCentre.Visible = false;
                 GrpBills.Visible = false;
                 GrpMain.Visible = true;
                 
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }



           
        }


        private void InnerDataDel(DataTable DT1)
        {
            try
            { 
                //string InvNo = txtCodeGen.Text + TxtLocationCode.Text + "-" + TxtVoucherNo.Text;
                string InvNo = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text; 
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string Flag = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);

                        string AccCode = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);
                        
                        if ((DtData4.Rows[j - 1]["VoucherNo"].ToString() == InvNo && DtData4.Rows[j - 1]["Flag"].ToString() == Flag & DtData4.Rows[j - 1]["AccCode"].ToString() == AccCode ))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void btnCostCancel_Click(object sender, EventArgs e)
        {
            txtAccCode.Text = "";
            txtFlag.Text = "";
            GrdCostCentre.Rows.Clear();
            PnlCostCentre.Visible = false;
            GrpBills.Visible = false;
            GrpMain.Visible = true;
        }

        private void GrdCostCentre_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            
            SW.SWRowHeaderNo(GrdCostCentre);
        }

        private void GrdCostCentre_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            // Call home to base

            //base.OnCellFormatting(args);



            // First row always displays

            if (e.RowIndex == 0)

                return;
            if (e.ColumnIndex == 0 || e.ColumnIndex == 2 || e.ColumnIndex == 3 || e.ColumnIndex == 4)
            {
                return;
            }

            DataGridViewCell currCell = GrdCostCentre.Rows[e.RowIndex].Cells[1];

            DataGridViewCell prevCell = GrdCostCentre.Rows[e.RowIndex - 1].Cells[1];


            if ((currCell.Value == prevCell.Value) || (currCell.Value != null && prevCell.Value != null && currCell.Value.ToString() == prevCell.Value.ToString()))
            {

                e.Value = string.Empty;

                e.FormattingApplied = true;

            }
        }


       



        private void GrdCostCentre_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            //e.AdvancedBorderStyle.Bottom = DataGridViewAdvancedCellBorderStyle.None;



            // Ignore column and row headers and first row

            if (e.RowIndex < 1 || e.ColumnIndex < 0)

                return;
            if (e.ColumnIndex == 0 || e.ColumnIndex == 2 || e.ColumnIndex == 3 || e.ColumnIndex == 4)
            {
                return;
            }

            DataGridViewCell currCell = GrdCostCentre.Rows[e.RowIndex].Cells[1];

            DataGridViewCell prevCell = GrdCostCentre.Rows[e.RowIndex - 1].Cells[1];

            if ((currCell.Value == prevCell.Value) || (currCell.Value != null && prevCell.Value != null && currCell.Value.ToString() == prevCell.Value.ToString()))
            {

                e.AdvancedBorderStyle.Top = DataGridViewAdvancedCellBorderStyle.None;

            }

            else
            {

                e.AdvancedBorderStyle.Top = e.AdvancedBorderStyle.Top;

            }
        }

        private void GrdBills_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            CallSubTotal();
        }

        private void GrdBills_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBills, 1, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdBills);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdBills.Rows.Insert(GrdBills.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdBills);
                string RefType = Convert.ToString(GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[0].Value);
                if (RefType == "New Ref.")
                {
                    if (Flag_D_C_BR == 1)
                    {
                        GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[8].Value = "Debit";
                    }
                    else 
                    {
                        GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[8].Value = "Credit";
                    }
                   // GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[2].Value = TxtVoucherDate.Text;
                    GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[2].ReadOnly = true;
                    GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[8].ReadOnly = true;
                }
                else
                {
                    GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[8].ReadOnly = true;
                }

                   // GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[4].Value = GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[3].Value;
                
                CallSubTotal();

                 
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdBills_Validated(object sender, EventArgs e)
        {
            string RefType = Convert.ToString(GrdBills.CurrentRow.Cells[0].Value);
            if (RefType == "New Ref.")
            {
                if (Flag_D_C_BR == 1)
                {
                    GrdBills.CurrentRow.Cells[8].Value = "Debit";
                }
                else
                {
                    GrdBills.CurrentRow.Cells[8].Value = "Credit";
                }
               // GrdBills.CurrentRow.Cells[2].Value = TxtVoucherDate.Text;
                GrdBills.CurrentRow.Cells[2].ReadOnly = true;
                GrdBills.CurrentRow.Cells[8].ReadOnly = true;

            }
            CallSubTotal();
        }

        private void btnBillsOk_Click(object sender, EventArgs e)
        {
            try
            {

                string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                string Flag = Convert.ToString(txtBillsFalg.Text);
                string AccCode = Convert.ToString(txtBilssAcc.Text);

                double CostAmount = 0, JournalAmount = 0;


                JournalAmount = Convert.ToDouble(txtAmount.Text);

                double dblTotal = 0;
                double CrTotal = 0;

                /*for (int i = 0; i < GrdBills.Rows.Count - 1; i++)
                {
                    if (GrdBills.Rows[i].Cells[6].Value != null)
                    {
                        if (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value) != 0)
                        {
                            if (GrdBills.Rows[i].Cells[8].Value != null)
                            {
                                if (GrdBills.Rows[i].Cells[8].Value.ToString() == "Debit")
                                {
                                    dblTotal = dblTotal + (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value));
                                }
                                else
                                {
                                    CrTotal = CrTotal + (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value));
                                }
                            }
                        }
                    }
                }
                if (dblTotal >= CrTotal)
                {
                    CostAmount = Math.Round((dblTotal - CrTotal),2);
                }
                else
                {
                    CostAmount = Math.Round((CrTotal - dblTotal),2);
                }

                if (JournalAmount != CostAmount)
                {
                    MessageBox.Show("Journal Amount and Bill Amount Mismatched");
                    return;
                }*/

                if (JournalAmount != Convert.ToDouble(txtBillTotal.Text))
                {
                    MessageBox.Show("Journal Amount and Bill Amount Mismatched");
                    return;
                }

                InnerDataDelBills(DtData3);

                DataRow DRow2 = null;
                for (int i = 0; i < GrdBills.RowCount - 1; i++)
                {
                    if (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value) > 0)
                    {
                        DRow2 = DtData3.NewRow();

                        DRow2["VoucherNo"] = Convert.ToString(com);
                        DRow2["Flag"] = Flag;
                        DRow2["AccCode"] = AccCode;
                        DRow2["AgainstBills"] = Convert.ToString(GrdBills.Rows[i].Cells[0].Value);
                        DRow2["BillNo"] = Convert.ToString(GrdBills.Rows[i].Cells[1].Value);
                        DRow2["BillDate"] = Convert.ToString(GrdBills.Rows[i].Cells[2].Value);
                        DRow2["BillAmount"] = Convert.ToDouble(GrdBills.Rows[i].Cells[3].Value);
                        DRow2["BalanceAmount"] = Convert.ToDouble(GrdBills.Rows[i].Cells[4].Value);
                        DRow2["CheckSelect"] = Convert.ToInt16(GrdBills.Rows[i].Cells[5].Value); ;
                        DRow2["AmountReceived"] = Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value);
                        DRow2["Balance"] = Convert.ToDouble(GrdBills.Rows[i].Cells[7].Value);
                        DRow2["CrDr"] = Convert.ToString(GrdBills.Rows[i].Cells[8].Value);
                        DRow2["VoucherNo2"] = Convert.ToString(GrdBills.Rows[i].Cells[9].Value);
                        DRow2["BillType"] = SW.SWGet_Name("voucher", "Tbl_VoucherType", "voucherName", Convert.ToString(GrdBills.Rows[i].Cells[10].Value));
                        //DRow2["BillType"] = Convert.ToString(GrdBills.Rows[i].Cells[10].Value);

                        DRow2["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                        DRow2["SlNo"] = Convert.ToInt32(i + 1);
                        DRow2["RowNo"] = Convert.ToInt32(GrdJournal.CurrentRow.Index + 1);
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdBills.Rows[i].Cells[11].Value)))
                        {
                            DRow2["DueDays"] = Convert.ToInt32(Convert.ToString(GrdBills.Rows[i].Cells[11].Value));
                        }
                        else
                        {
                            DRow2["DueDays"] = 0;
                        }
                        DtData3.Rows.Add(DRow2);
                        DtAllocate3 = DtData3;
                    }
                }


                txtBilssAcc.Text = "";
                txtBillsFalg.Text = "";

                PnlCostCentre.Visible = false;
                GrpBills.Visible = false;
                GrpMain.Visible = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }


        private void InnerDataDelBills(DataTable DT1)
        {
            try
            {
              // string InvNo = txtCodeGen.Text + TxtLocationCode.Text + "-" + TxtVoucherNo.Text;
                string InvNo = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string Flag = txtBillsFalg.Text;
                        string AccCode = txtBilssAcc.Text;

                        if ((DtData3.Rows[j - 1]["VoucherNo"].ToString() == InvNo && DtData3.Rows[j - 1]["Flag"].ToString() == Flag & DtData3.Rows[j - 1]["AccCode"].ToString() == AccCode))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnBillsCancel_Click(object sender, EventArgs e)
        {
            try
            {
                txtBilssAcc.Text = "";
                txtBillsFalg.Text = "";
                GrdBills.Rows.Clear();
                PnlCostCentre.Visible = false;
                GrpBills.Visible = false;
                GrpMain.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void VisibleTrue()
        {
            try
            {
                TxtLocationCode.Visible = false;
                TxtLocName.Visible = false;
                TxtLocCode.Visible = false;
                TxtVoucherNo.Visible = false;
                TxtVoucherDate.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void GrdJournal_Validated(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdCostCentre_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdCostCentre_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void GrdBills_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == 5)
                {
                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GrdBills.Rows[e.RowIndex].Cells[5].Value);
                    if (SelectVal == 1)
                    {
                        GrdBills.Rows[e.RowIndex].Cells[7].Value = (Convert.ToDouble(GrdBills.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdBills.Rows[e.RowIndex].Cells[6].Value));
                    }

                    GrdBills.Rows[e.RowIndex].Cells[6].Value = GrdBills.Rows[e.RowIndex].Cells[4].Value;
                    CallSubTotal();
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

        private void GrdBills_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == 6)
                {
                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GrdBills.Rows[e.RowIndex].Cells[5].Value);
                    if (SelectVal == 1)
                    {
                        GrdBills.Rows[e.RowIndex].Cells[7].Value = (Convert.ToDouble(GrdBills.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdBills.Rows[e.RowIndex].Cells[6].Value));
                    }
                    else
                    {
                        GrdBills.Rows[e.RowIndex].Cells[6].Value = "0.00";
                        GrdBills.Rows[e.RowIndex].Cells[7].Value = "0.00";
                    }
                }

                string RefType = Convert.ToString(GrdBills.Rows[e.RowIndex].Cells[0].Value);
                if (RefType == "New Ref.")
                {
                    if (Flag_D_C_BR == 1)
                    {
                        GrdBills.Rows[e.RowIndex].Cells[8].Value = "Debit";                        
                    }
                    else
                    {
                        GrdBills.Rows[e.RowIndex].Cells[8].Value = "Credit";
                    }
                  //  GrdBills.Rows[e.RowIndex].Cells[2].Value = TxtVoucherDate.Text;
                    GrdBills.Rows[e.RowIndex].Cells[2].ReadOnly = false;
                    GrdBills.Rows[e.RowIndex].Cells[8].ReadOnly = true;


                    //if (e.ColumnIndex == 3)
                    //{
                    //    GrdBills.Rows[e.RowIndex].Cells[4].Value = GrdBills.Rows[e.RowIndex].Cells[3].Value;
                    //}
                }
                else
                {
                    GrdBills.Rows[e.RowIndex].Cells[8].ReadOnly = true;
                }
               
                    if (e.ColumnIndex == 1)
                    {
                        DataTable Dt = new DataTable();
                        Dt = BL.SelectBankPayments("", "CheckBill", MdlAuto.StrAccYear, "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(), "", GrdBills.CurrentRow.Cells[1].Value.ToString());
                        if (Dt.Rows.Count > 0)
                        {
                            MessageBox.Show("Bill No Already Exist", SW.strCompanyName);
                            GrdBills.CurrentRow.Cells[1].Value = "";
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

        private void GrdBills_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == 5)
                {
                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GrdBills.Rows[e.RowIndex].Cells[5].Value);
                    if (SelectVal == 1)
                    {
                        GrdBills.Rows[e.RowIndex].Cells[6].Value = GrdBills.Rows[e.RowIndex].Cells[4].Value;
                    }
                    else
                    {
                        GrdBills.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    }
                    if (GrdBills.Rows[e.RowIndex].Cells[8].Value != null)
                    {
                        CallSubTotal();
                    }

                }

                if (e.ColumnIndex == 0)
                {
                    if (GrdBills.Rows[e.RowIndex].Cells[0].Value == "New Ref.")
                    {
                        GrdBills.Rows[e.RowIndex].Cells[1].Value = "Advance";
                        GrdBills.Rows[e.RowIndex].Cells[3].Value = "0.00";
                        GrdBills.Rows[e.RowIndex].Cells[4].Value = "0.00";
                      // GrdBills.Rows[e.RowIndex].Cells[2].Value = TxtVoucherDate.Text;
                    }
                }

                string RefType = Convert.ToString(GrdBills.Rows[e.RowIndex].Cells[0].Value);
                if (RefType == "New Ref.")
                {
                    if (Flag_D_C_BR == 1)
                    {
                        GrdBills.Rows[e.RowIndex].Cells[8].Value = "Debit";
                    }
                    else
                    {
                        GrdBills.Rows[e.RowIndex].Cells[8].Value = "Credit";
                    }
                   // GrdBills.Rows[e.RowIndex].Cells[2].Value = TxtVoucherDate.Text;
                    GrdBills.Rows[e.RowIndex].Cells[2].ReadOnly = false;
                    GrdBills.Rows[e.RowIndex].Cells[8].ReadOnly = true;
                }
                LockColumn(GrdBills.CurrentRow.Index);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CallSubTotal()
        {
            try
            {
                double dblTotal = 0;
                double CrTotal = 0;
                double NewReffTotal = 0;
                double NewReffCrTotal = 0;

                for (int i = 0; i < GrdBills.Rows.Count - 1; i++)
                {
                    if (GrdBills.Rows[i].Cells[6].Value != null)
                    {
                        if (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value) != 0)
                        {
                            if (GrdBills.Rows[i].Cells[8].Value != null)
                            {
                                /*if (GrdBills.Rows[i].Cells[8].Value.ToString() == "Debit")
                                {
                                    dblTotal = dblTotal + (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value));
                                }
                                else
                                {
                                    CrTotal = CrTotal + (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value));
                                }*/

                                if (GrdBills.Rows[i].Cells[8].Value.ToString() == "Credit" && GrdBills.Rows[i].Cells[0].Value.ToString() == "Against Ref.")
                                {
                                    CrTotal = CrTotal + (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value));
                                }

                                else if (GrdBills.Rows[i].Cells[8].Value.ToString() == "Debit" && GrdBills.Rows[i].Cells[0].Value.ToString() == "Against Ref.")
                                {
                                    dblTotal = dblTotal + (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value));
                                }
                                else if (GrdBills.Rows[i].Cells[8].Value.ToString() == "Debit" && GrdBills.Rows[i].Cells[0].Value.ToString() == "New Ref.")
                                {
                                    NewReffTotal = NewReffTotal + (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value));
                                }
                                else if (GrdBills.Rows[i].Cells[8].Value.ToString() == "Credit" && GrdBills.Rows[i].Cells[0].Value.ToString() == "New Ref.")
                                {
                                    NewReffCrTotal = NewReffCrTotal + (Convert.ToDouble(GrdBills.Rows[i].Cells[6].Value));
                                }
                            }
                        }
                    }
                }
                //if (dblTotal >= CrTotal)
                //{
                //    txtBillTotal.Text = (dblTotal - CrTotal).ToString();
                //}
                //else
                //{
                //    txtBillTotal.Text = (CrTotal - dblTotal).ToString();
                //}
                if (Flag_D_C_BR == 1)
                {
                    txtBillTotal.Text = Math.Round(((CrTotal - dblTotal) + NewReffTotal), 2).ToString();
                    //txtBillTotal.Text = Math.Round(((dblTotal - CrTotal) + NewReffTotal), 2).ToString();
                }
                else
                {
                    txtBillTotal.Text = Math.Round(((dblTotal - CrTotal) + NewReffCrTotal), 2).ToString();
                    //txtBillTotal.Text = Math.Round(((CrTotal - dblTotal) + NewReffCrTotal), 2).ToString();                    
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

        private void GrdBills_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == 5)
                {
                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GrdBills.Rows[e.RowIndex].Cells[5].Value);
                    if (SelectVal == 1)
                    {
                        GrdBills.Rows[e.RowIndex].Cells[6].Value = GrdBills.Rows[e.RowIndex].Cells[4].Value;
                    }
                    else
                    {
                        GrdBills.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    }

                }
                string RefType = Convert.ToString(GrdBills.Rows[e.RowIndex].Cells[0].Value);
                if (RefType == "New Ref.")
                {
                    if (Flag_D_C_BR == 1)
                    {
                        GrdBills.Rows[e.RowIndex].Cells[8].Value = "Debit";
                    }
                    else
                    {
                        GrdBills.Rows[e.RowIndex].Cells[8].Value = "Credit";
                    }
                    if (!string.IsNullOrEmpty(Convert.ToString(TxtVoucherDate.Text)))
                    {
                       // GrdBills.Rows[e.RowIndex].Cells[2].Value = TxtVoucherDate.Text;
                    }
                    GrdBills.Rows[e.RowIndex].Cells[2].ReadOnly = false;
                    GrdBills.Rows[e.RowIndex].Cells[8].ReadOnly = true;
                }
                LockColumn(GrdBills.CurrentRow.Index);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCostCentre_CellFormatting_1(object sender, DataGridViewCellFormattingEventArgs e)
        {

        }

        private void GrdJournal_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex != -1)
                {
                    if (e.ColumnIndex == 0 && GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        string a = "acdefghijklmnopqrsuvwxyz";
                        string b = a.ToUpper();
                        Regex objAlphaPattern = new Regex(a);
                        Regex objAlphaPattern1 = new Regex(b);

                        if (objAlphaPattern.IsMatch(GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()) || objAlphaPattern1.IsMatch(GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString()))
                        {
                            GrdJournal.Columns[e.ColumnIndex].Selected = false;
                            GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                        }
                        else
                        {
                            string asad = Convert.ToString(GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            string coval = Convert.ToString(GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value);
                            if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY" || coval == "by")
                            {
                                Double TotalDebit = 0.00, TotalCredit = 0.00;
                                for (int i = 1; i < GrdJournal.RowCount - 1; i++)
                                {
                                    TotalDebit = TotalDebit + Convert.ToDouble(GrdJournal.Rows[i].Cells[3].Value);
                                    TotalCredit = TotalCredit + Convert.ToDouble(GrdJournal.Rows[i].Cells[4].Value);
                                }
                                GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                                GrdJournal.Rows[e.RowIndex].Cells[3].Value = "0.00";
                                GrdJournal.Rows[e.RowIndex].Cells[4].Value = "0.00";
                            }
                            else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO" || coval == "to")
                            {
                                Double TotalDebit = 0.00, TotalCredit = 0.00;
                                for (int i = 0; i < GrdJournal.RowCount - 2; i++)
                                {
                                    TotalDebit = TotalDebit + Convert.ToDouble(GrdJournal.Rows[i].Cells[3].Value);
                                    TotalCredit = TotalCredit + Convert.ToDouble(GrdJournal.Rows[i].Cells[4].Value);
                                }
                                GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                                GrdJournal.Rows[e.RowIndex].Cells[4].Value = "0.00";
                                GrdJournal.Rows[e.RowIndex].Cells[3].Value = "0.00";

                            }
                            else
                            {
                                MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                                GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
                            }
                        }
                    }
                    else if (e.ColumnIndex == 3 || e.ColumnIndex == 4) //&& GrdBankPayment.Rows[e.RowIndex].Cells[e.ColumnIndex].Value.ToString().Length > 0)
                    {
                        String CostCenterApplicable, Expense;
                        CostCenterApplicable = SW.SWGet_NameTwo("CostCentreApplicable", "tbl_account", "AccCode", Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);
                        if (CostCenterApplicable == "YES")
                        {
                            Expense = SW.SWGet_NameTwo("MainGroup", "tbl_account", "AccCode", Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);
                            GrpMain.Visible = false;
                            GrpBills.Visible = false;
                            PnlCostCentre.Visible = true;
                            PnlCostCentre.BringToFront();

                            if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                            {
                                txtCostCenterAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[3].Value);
                            }
                            else
                            {

                                txtCostCenterAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[4].Value);
                            }
                            string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                            txtFlag.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);
                            txtAccCode.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);

                            if (DtData4.Rows.Count > 0)
                            {
                                GrdCostCentre.Rows.Clear();

                                // string com = txtCodeGen.Text + TxtLocationCode.Text + "-" + TxtVoucherNo.Text;// +"/" + TxtAccountYear.Text;
                                int row = 0;

                                for (int i = 0; i < DtData4.Rows.Count; i++)
                                {

                                    if ((DtData4.Rows[i]["VoucherNo"].ToString() == com.ToString()) & (DtData4.Rows[i]["Flag"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value)) & (DtData4.Rows[i]["AccCode"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value)))
                                    {

                                        GrdCostCentre.Rows.Add();

                                        GrdCostCentre.Rows[row].Cells[0].Value = DtData4.Rows[i]["LocationCode1"].ToString();
                                        GrdCostCentre.Rows[row].Cells[1].Value = DtData4.Rows[i]["LocationName1"].ToString();
                                        GrdCostCentre.Rows[row].Cells[2].Value = DtData4.Rows[i]["CostcenterCode"].ToString();
                                        GrdCostCentre.Rows[row].Cells[3].Value = DtData4.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCentre.Rows[row].Cells[4].Value = DtData4.Rows[i]["Amount"].ToString();
                                        row += 1;
                                    }


                                }
                                if (row == 0)
                                {
                                    dt = BL.SelectGeneralJournal(TxtVoucherNo.Text, "CostCenter", "", "", "", TxtLocationCode.Text, Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value));
                                    GrdCostCentre.Rows.Clear();
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            GrdCostCentre.Rows.Add();

                                            GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                            GrdCostCentre.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                            GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                                            GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                            GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

                                        }
                                    }
                                }
                            }
                            else
                            {
                                dt = BL.SelectGeneralJournal(TxtVoucherNo.Text, "CostCenter", "", "", "", TxtLocationCode.Text, Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value));
                                GrdCostCentre.Rows.Clear();
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        GrdCostCentre.Rows.Add();

                                        GrdCostCentre.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                                        GrdCostCentre.Rows[i].Cells[1].Value = dt.Rows[i]["LocationName"].ToString();
                                        GrdCostCentre.Rows[i].Cells[2].Value = dt.Rows[i]["CostcenterCode"].ToString();
                                        GrdCostCentre.Rows[i].Cells[3].Value = dt.Rows[i]["CostCenterName"].ToString();
                                        GrdCostCentre.Rows[i].Cells[4].Value = "0.00";

                                    }
                                }
                            }
                        }

                        else
                        {



                            if (Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value) != "")// && Convert.ToDouble(GrdBankPayment.CurrentRow.Cells[3].Value) > 0)
                            {
                                String dtbillref = SW.SWGet_NameTwo("billreference", "tbl_account", "AccCode", Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value), "AccYear", MdlAuto.StrAccYear);

                                if (dtbillref == "YES")
                                {
                                    if (e.ColumnIndex == 4)
                                    {
                                        Flag_D_C_BR = 0;
                                    }
                                    else
                                    {
                                        Flag_D_C_BR = 1;
                                    }
                                    GrpMain.Visible = false;
                                    PnlCostCentre.Visible = false;
                                    GrpBills.Visible = true;
                                    int intBillCount = 0;
                                    if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                                    {
                                        txtAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[3].Value);
                                    }
                                    else
                                    {

                                        txtAmount.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[4].Value);
                                    }
                                    txtBillsFalg.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value);
                                    txtBilssAcc.Text = Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value);
                                    string com = TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text;
                                    if (DtData3.Rows.Count > 0)
                                    {
                                        GrdBills.Rows.Clear();

                                        int row = 0;

                                        for (int i = 0; i < DtData3.Rows.Count; i++)
                                        {

                                            if ((DtData3.Rows[i]["VoucherNo"].ToString() == com.ToString()) & (DtData3.Rows[i]["Flag"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value)) & (DtData3.Rows[i]["AccCode"].ToString() == Convert.ToString(GrdJournal.CurrentRow.Cells[1].Value)))
                                            {

                                                GrdBills.Rows.Add();

                                                GrdBills.Rows[intBillCount].Cells[0].Value = DtData3.Rows[i]["AgainstBills"].ToString();
                                                GrdBills.Rows[intBillCount].Cells[1].Value = DtData3.Rows[i]["BillNo"].ToString();
                                                GrdBills.Rows[intBillCount].Cells[2].Value = Convert.ToDateTime(DtData3.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                                GrdBills.Rows[intBillCount].Cells[3].Value = DtData3.Rows[i]["BillAmount"].ToString();
                                                GrdBills.Rows[intBillCount].Cells[4].Value = DtData3.Rows[i]["BalanceAmount"].ToString();

                                                GrdBills.Rows[intBillCount].Cells[5].Value = Convert.ToInt16(DtData3.Rows[i]["CheckSelect"].ToString());
                                                GrdBills.Rows[intBillCount].Cells[6].Value = DtData3.Rows[i]["AmountReceived"].ToString();
                                                GrdBills.Rows[intBillCount].Cells[7].Value = DtData3.Rows[i]["Balance"].ToString();
                                                GrdBills.Rows[intBillCount].Cells[8].Value = DtData3.Rows[i]["CrDr"].ToString();
                                                GrdBills.Rows[intBillCount].Cells[9].Value = DtData3.Rows[i]["VoucherNo2"].ToString();
                                                //GrdBills.Rows[intBillCount].Cells[10].Value = DtData3.Rows[i]["BillType"].ToString();

                                                string Bill = DtData3.Rows[i]["BillType"].ToString();

                                                GrdBills.Rows[intBillCount].Cells[10].Value = SW.SWGet_Name("voucherName", "Tbl_VoucherType", "voucher", Bill);
                                                GrdBills.Rows[intBillCount].Cells[11].Value = DtData3.Rows[i]["DueDays"].ToString();
                                                intBillCount = intBillCount + 1;
                                            }


                                        }
                                        //if (GrdBills.Rows.Count <= 1)
                                        {
                                            //GrdBills.Rows.Clear();
                                            dt = BL.SelectGeneralJournal(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "BalanceBills" ,  MdlAuto.StrAccYear, "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(), "");
                                            if (dt.Rows.Count > 0)
                                            {
                                                for (int i = 0; i < dt.Rows.Count; i++)
                                                {
                                                    GrdBills.Rows.Add();
                                                    GrdBills.Rows[intBillCount].Cells[0].Value = "Against Ref.";
                                                    GrdBills.Rows[intBillCount].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                                    GrdBills.Rows[intBillCount].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                                    GrdBills.Rows[intBillCount].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                                    GrdBills.Rows[intBillCount].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                                    GrdBills.Rows[intBillCount].Cells[8].Value = dt.Rows[i]["CrDr"].ToString();
                                                    GrdBills.Rows[intBillCount].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();
                                                    DataTable BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(), "", "");
                                                    if (BillType.Rows.Count > 0)
                                                    {
                                                        string Bill = BillType.Rows[0]["BillType"].ToString();

                                                        GrdBills.Rows[intBillCount].Cells[10].Value = SW.SWGet_Name("voucherName", "Tbl_VoucherType", "voucher", Bill);

                                                        //GrdBills.Rows[intBillCount].Cells[10].Value = BillType.Rows[0]["BillType"].ToString();
                                                    }
                                                    GrdBills.Rows[intBillCount].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                                    intBillCount = intBillCount + 1;
                                                }

                                            }
                                            else
                                            {
                                                //GrdBills.Rows.Clear();
                                                GrdBills.Rows.Add();
                                                GrdBills.Rows[0].Cells[0].Value = "New Ref.";
                                                GrdBills.Rows[0].Cells[1].Value = "Advance";
                                                GrdBills.Rows[0].Cells[2].Value = "";
                                                GrdBills.Rows[0].Cells[3].Value = "0.00";
                                                GrdBills.Rows[0].Cells[4].Value = "0.00";
                                                GrdBills.Rows[0].Cells[6].Value = "0.00";
                                                GrdBills.Rows[0].Cells[7].Value = "0.00";
                                                GrdBills.Rows[0].Cells[8].Value = "Debit";
                                                GrdBills.Rows[0].Cells[9].Value = "";
                                            }
                                        }

                                    }
                                    else
                                    {


                                        GrdBills.Rows.Clear();
                                        dt = BL.SelectGeneralJournal(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text, "BalanceBills",MdlAuto.StrAccYear, "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(),TxtVoucherDate.Text);
                                        if (dt.Rows.Count > 0)
                                        {
                                            for (int i = 0; i < dt.Rows.Count; i++)
                                            {
                                                GrdBills.Rows.Add();
                                                GrdBills.Rows[i].Cells[0].Value = "Against Ref.";
                                                GrdBills.Rows[i].Cells[1].Value = dt.Rows[i]["BillNo"].ToString();
                                                GrdBills.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"].ToString()).ToString("dd/MM/yyyy");
                                                GrdBills.Rows[i].Cells[3].Value = dt.Rows[i]["BillAmount"].ToString();
                                                GrdBills.Rows[i].Cells[4].Value = dt.Rows[i]["BalAmt"].ToString();
                                                GrdBills.Rows[i].Cells[8].Value = dt.Rows[i]["CrDr"].ToString();
                                                GrdBills.Rows[i].Cells[9].Value = dt.Rows[i]["VoucherNo"].ToString();
                                                DataTable BillType = BL.SelectBankPayments(dt.Rows[i]["VoucherNo"].ToString(), "BillType", "", "", "", GrdJournal.CurrentRow.Cells[1].Value.ToString(), "", "");
                                                if (BillType.Rows.Count > 0)
                                                {
                                                    string Bill = BillType.Rows[0]["BillType"].ToString();
                                                    GrdBills.Rows[i].Cells[10].Value = SW.SWGet_Name("voucherName", "Tbl_VoucherType", "voucher", Bill);
                                                    //GrdBills.Rows[i].Cells[10].Value = BillType.Rows[0]["BillType"].ToString();
                                                }
                                                GrdBills.Rows[i].Cells[11].Value = dt.Rows[i]["DueDays"].ToString();
                                            }

                                        }
                                        else
                                        {
                                            GrdBills.Rows.Clear();
                                            GrdBills.Rows.Add();
                                            GrdBills.Rows[0].Cells[0].Value = "New Ref.";
                                            GrdBills.Rows[0].Cells[1].Value = "Advance";
                                            GrdBills.Rows[0].Cells[2].Value = "";
                                            GrdBills.Rows[0].Cells[3].Value = "0.00";
                                            GrdBills.Rows[0].Cells[4].Value = "0.00";
                                            GrdBills.Rows[0].Cells[6].Value = "0.00";
                                            GrdBills.Rows[0].Cells[7].Value = "0.00";
                                            GrdBills.Rows[0].Cells[8].Value = "Debit";
                                            GrdBills.Rows[0].Cells[9].Value = "";
                                        }
                                    }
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

        private void LockColumn(int ColNo)
        {

            if (Convert.ToString(GrdBills.Rows[ColNo].Cells[0].Value) == "Against Ref.")
            {
                GrdBills.Rows[ColNo].Cells[0].ReadOnly = true;
                GrdBills.Rows[ColNo].Cells[1].ReadOnly = true;
                GrdBills.Rows[ColNo].Cells[2].ReadOnly = true;
                GrdBills.Rows[ColNo].Cells[3].ReadOnly = true;
                GrdBills.Rows[ColNo].Cells[4].ReadOnly = true;
                GrdBills.Rows[ColNo].Cells[5].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[6].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[7].ReadOnly = true;
                GrdBills.Rows[ColNo].Cells[8].ReadOnly = true;
                GrdBills.Rows[ColNo].Cells[9].ReadOnly = true;
                GrdBills.Rows[ColNo].Cells[11].ReadOnly = true;
            }
            else
            {
                GrdBills.Rows[ColNo].Cells[0].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[1].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[2].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[3].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[4].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[5].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[6].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[7].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[8].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[9].ReadOnly = false;
                GrdBills.Rows[ColNo].Cells[11].ReadOnly = true;
            }
        }

        private void label9_Click(object sender, EventArgs e)
        {

        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Loct");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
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

                if (txtSLocationCode.Text == "Press F1 For Help")
                {
                    txtSLocationCode.Text = "";
                    txtSLocationCode.ForeColor = Color.Black;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                      
                    }
                }
                else if (e.KeyCode == Keys.Back)
                {
                    txtSLocationCode.Clear();
                    txtSLocationName.Clear();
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Loct");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtSLocationCode.Clear();
                    txtSLocationName.Clear();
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                        
                    }
                }
                else if (e.KeyCode == Keys.Back)
                {
                    txtSAccCode.Clear();
                    txtSAccName.Clear();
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

        private void txtSAccName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtSAccCode.Clear();
                    txtSAccName.Clear();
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
                if (TxtSVoucherNo.Text == "Press F1 For Help")
                {
                    TxtSVoucherNo.Text = "";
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
                if (TxtSVoucherNo.Text == "")
                {
                    TxtSVoucherNo.ForeColor = Color.Gray;
                    TxtSVoucherNo.Text = "Press F1 For Help";
                    this.TxtSVoucherNo.Leave += new System.EventHandler(this.TxtSVoucherNo_Leave);
                    this.TxtSVoucherNo.Enter += new System.EventHandler(this.TxtSVoucherNo_Enter);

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
                
                    String LocationCode = Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value);
                    dt = BL.SelectGeneralJournal(TxtSVoucherNo.Text, "BtnProcess", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, txtSLocationCode.Text, txtSAccCode.Text);
                    GrdSJournal.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSJournal.Rows.Add();
                            GrdSJournal.Rows[i].Cells[0].Value = dt.Rows[i]["VocherNo"].ToString();
                            GrdSJournal.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VocherDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdSJournal.Rows[i].Cells[2].Value = dt.Rows[i]["Amount"].ToString();
                            GrdSJournal.Rows[i].Cells[3].Value = dt.Rows[i]["LocationCode"].ToString();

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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                Emp();
                Fill();
                Emp1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdJournal_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdJournal.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("ByAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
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

        private void GrdJournal_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdJournal.CurrentCell.ColumnIndex == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ByAccount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralJournal");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void GrdBills_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {

                bool SelectVal = Convert.ToBoolean(GrdBills.Rows[e.RowIndex].Cells[5].Value);
                if (SelectVal == true)
                {
                    GrdBills.Rows[e.RowIndex].Cells[7].Value = (Convert.ToDouble(GrdBills.Rows[e.RowIndex].Cells[4].Value) - Convert.ToDouble(GrdBills.Rows[e.RowIndex].Cells[6].Value));
                }

                if (string.IsNullOrEmpty(Convert.ToString(GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[6].Value) == 0)
                {
                    GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[6].Value = GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[4].Value;
                }
                CallSubTotal();

                if (txtAmount.Text == "") txtAmount.Text = "0.00";
                if (txtBillTotal.Text == "") txtBillTotal.Text = "0.00";

                if ((Convert.ToDouble(txtBillTotal.Text) > Convert.ToDouble(txtAmount.Text)))
                {
                    MessageBox.Show("Total should equal to Bill Amount", SW.strCompanyName);
                    return;
                }

            }
        }

        private void GrdBills_CellMouseDown(object sender, DataGridViewCellMouseEventArgs e)
        {
            //if (e.ColumnIndex == 5)
            //{
            //    GrdBills.Rows[e.RowIndex].Cells[6].Value = GrdBills.Rows[e.RowIndex].Cells[4].Value;
            //    CallSubTotal();

            //}
        }

        private void GrdBills_CellMouseUp(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 5)
            {
                int SelectVal = 0;
                SelectVal = Convert.ToInt32(GrdBills.Rows[e.RowIndex].Cells[5].Value);
                if (SelectVal == 0)
                {
                    GrdBills.Rows[e.RowIndex].Cells[6].Value = "0.00";
                    GrdBills.Rows[e.RowIndex].Cells[7].Value = "0.00";
                }
                else
                {
                    if (string.IsNullOrEmpty(Convert.ToString(GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[6].Value) == 0)
                    {
                        GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[6].Value = GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[4].Value;
                    }
                }


                if (string.IsNullOrEmpty(Convert.ToString(GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[6].Value)) || Convert.ToDouble(GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[6].Value) == 0)
                {
                    GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[6].Value = GrdBills.Rows[GrdBills.CurrentRow.Index].Cells[4].Value;
                }


                CallSubTotal();

            }
        }

        private void txtSAccName_TextChanged(object sender, EventArgs e)
        {

        }

        public void LedgerCall(string VoucherNo)
        {
            SW.SetFunctionalrights("Accounts", "General Journal");
            SW.SWCntrlsClear(this);
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            DTP1.Enabled = false;
            string Vou = VoucherNo;
            TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_GeneralJournalHd", "VocherNo", VoucherNo);
            TxtVoucherNo.Text = Vou.ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length) + 4);
            TxtVoucherDate.Text = Convert.ToDateTime(SW.SWGet_Name("VocherDate", "Tbl_GeneralJournalHd", "VocherNo", VoucherNo)).ToString("dd/MM/yyyy");
            DisplayHeaderTable(VoucherNo, "SelectHd");
            DisplayDtTable(VoucherNo, "SelectDt");
            DisplayInnerTable(VoucherNo, "SelectInner");
            DisplayBillTable(VoucherNo, "Bills");
            SW.SWFormButtonStatus(this, "Update");

        }

        private void TxtNarration_Enter(object sender, EventArgs e)
        {
            label45.Visible = true;
            label46.Visible = true;
        }

        private void TxtNarration_Leave(object sender, EventArgs e)
        {
            label45.Visible = false;
            label46.Visible = false;
        }

        private void TxtNarration_KeyDown(object sender, KeyEventArgs e)
        {
             DataTable Dt = new DataTable();
            if (e.Alt && e.KeyCode == Keys.V)
            {
                Dt = BL.SelectNarration("", "GeneralJournalLastVoucher", "");
                if (Dt.Rows.Count > 0)
                {
                    TxtNarration.Text = Dt.Rows[0]["Narration"].ToString();
                }
            }
            else if (e.Alt && e.KeyCode == Keys.L)
            {
                if (GrdJournal.Rows[0].Cells[1].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdJournal.Rows[0].Cells[1].Value)))
                    {
                        string Acccode = Convert.ToString(GrdJournal.Rows[0].Cells[1].Value);
                        Dt = BL.SelectNarration("", "GeneralJournalLastLedger", Acccode);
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
            SW.TapChangeEvent(TbJournal, e);
            base.OnKeyDown(e);

        }


          private bool InnerGridChk()
        {
            bool ChkQty = true;

            for (int i = 0; i < GrdJournal.RowCount - 1; i++)
            {
                string AccCode = Convert.ToString(GrdJournal.Rows[i].Cells[1].Value);
                string Row_Id = Convert.ToString(i+1);
                Double Amount = 0.00;
                if (GrdJournal.Rows[i].Cells[0].Value.ToString() == "BY")
                {
                    Amount = Convert.ToDouble(GrdJournal.Rows[i].Cells[3].Value);
                }
                else
                {
                    Amount = Convert.ToDouble(GrdJournal.Rows[i].Cells[4].Value);
                }

                int intCount = DtData3.Rows.Count;
                double totalamount = 0, CrTotal = 0, dblTotal = 0, NewReffTotal = 0, NewReffDebitTotal=0;

                DataTable dts = new DataTable();
                String dtbillref = SW.SWGet_Name("billreference", "tbl_account", "AccCode", Convert.ToString(GrdJournal.Rows[i].Cells[1].Value));

                if (dtbillref == "YES")
                {
                    while (intCount > 0)
                    {
                        if (DtData3.Rows[intCount - 1]["RowNo"].ToString() == Row_Id)
                        {
                            if (DtData3.Rows[intCount - 1]["AccCode"].ToString() == AccCode && DtData3.Rows[intCount - 1]["CrDr"].ToString() == "Debit" && DtData3.Rows[intCount - 1]["AgainstBills"].ToString() == "Against Ref.")
                            {
                                dblTotal = dblTotal + Convert.ToDouble(DtData3.Rows[intCount - 1]["AmountReceived"]);
                            }
                            else if (DtData3.Rows[intCount - 1]["AccCode"].ToString() == AccCode && DtData3.Rows[intCount - 1]["CrDr"].ToString() == "Credit" && DtData3.Rows[intCount - 1]["AgainstBills"].ToString() == "Against Ref.")
                            {
                                CrTotal = CrTotal + Convert.ToDouble(DtData3.Rows[intCount - 1]["AmountReceived"]);
                            }
                            else if (DtData3.Rows[intCount - 1]["AccCode"].ToString() == AccCode && DtData3.Rows[intCount - 1]["CrDr"].ToString() == "Credit" && DtData3.Rows[intCount - 1]["AgainstBills"].ToString() == "New Ref.")
                            {
                                NewReffTotal = NewReffTotal + Convert.ToDouble(DtData3.Rows[intCount - 1]["AmountReceived"]);
                            }
                            else if (DtData3.Rows[intCount - 1]["AccCode"].ToString() == AccCode && DtData3.Rows[intCount - 1]["CrDr"].ToString() == "Debit" && DtData3.Rows[intCount - 1]["AgainstBills"].ToString() == "New Ref.")
                            {
                                NewReffDebitTotal = NewReffDebitTotal + Convert.ToDouble(DtData3.Rows[intCount - 1]["AmountReceived"]);
                            }
                        }
                        intCount -= 1;
                    }

                  //  totalamount = (((dblTotal - CrTotal) + NewReffTotal) - NewReffDebitTotal); 
                    if (GrdJournal.Rows[i].Cells[0].Value.ToString() == "BY")
                    {
                        ////  totalamount = (((dblTotal - CrTotal) + NewReffDebitTotal) - NewReffTotal);
                        //totalamount = Math.Round(((dblTotal - CrTotal) + NewReffDebitTotal), 2);
                        totalamount = (((CrTotal - dblTotal) + NewReffDebitTotal) - NewReffTotal);
                        
                    }
                    else
                    {
                       // totalamount = Math.Round(((CrTotal - dblTotal) + NewReffTotal), 2);
                       //// totalamount = (((CrTotal - dblTotal) + NewReffDebitTotal) - NewReffTotal);
                        totalamount = (((dblTotal - CrTotal) + NewReffTotal) - NewReffDebitTotal);
                    }                    
                    if (Math.Round(Amount, 2) != Math.Round(totalamount, 2))
                    {
                        ChkQty = false;
                        MessageBox.Show("Billreference Amount Not Matched", SW.strCompanyName);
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


          private bool ChkInnerQtyNew()
          {
              bool ChkQty = true;
              string AccCode, Status,ByTo;
              Double Schqty = 0, SchDtQty = 0;
              for (int i = 0; i < GrdJournal.Rows.Count - 1; i++)
              {
                  AccCode = Convert.ToString(GrdJournal.Rows[i].Cells[1].Value);
                  ByTo = Convert.ToString(GrdJournal.Rows[i].Cells[0].Value);
                      if (GrdJournal.Rows[i].Cells[0].Value.ToString() == "BY")
                      {
                          Schqty = Convert.ToDouble(GrdJournal.Rows[i].Cells[3].Value);
                      }
                      else
                      {
                          Schqty = Convert.ToDouble(GrdJournal.Rows[i].Cells[4].Value);
                      }

                      Status = Convert.ToString(SW.SWGet_NameTwo("billreference", "Tbl_Account", "AccCode", AccCode, "AccYear", TxtAccountYear.Text));
                      Status = "";
                      Status = Convert.ToString(SW.SWGet_NameTwo("CostCentreApplicable", "Tbl_Account", "AccCode", AccCode, "AccYear", TxtAccountYear.Text));
                      if (Status == "YES")
                      {
                          string VoucherNo = Convert.ToString(TxtLocationCode.Text + txtCodeGen.Text + TxtVoucherNo.Text);
                          int inti = 0;
                          int intj = 0;
                          intj = DtData4.Rows.Count;
                          SchDtQty = 0;
                          int intr = 0;
                          intr = 0;
                          for (inti = 0; inti <= intj - 1; inti++)
                          {
                              if ((DtData4.Rows[inti]["VoucherNo"].ToString() == VoucherNo) & (DtData4.Rows[inti]["AccCode"].ToString() == AccCode) & (DtData4.Rows[inti]["Flag"].ToString() == ByTo))
                              {
                                  SchDtQty = SchDtQty + Convert.ToDouble(DtData4.Rows[inti]["Amount"].ToString());
                                  intr += 1;
                              }
                          }

                          if (Schqty != SchDtQty)
                          {
                              MessageBox.Show("Cost Center Should be Mismatched in Row ::" + (i + 1), SW.strCompanyName);
                              ChkQty = false;
                              goto End;
                          }
                          SchDtQty = 0;



                      }

                  
              }


          End:
              return ChkQty;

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
       
    
