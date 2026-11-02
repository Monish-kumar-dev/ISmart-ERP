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
    public partial class FrmJournal : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;
        DataTable dt = new DataTable();
        SqlConnection con;
        string FlagG = "GJ";
        string FlagByTo;

        public FrmJournal()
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
                FlagG = "GJ";
                txtCodeGen.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyMMdd");
                IntIncNo = SW.SWGetMaxCode1("viwJournalIncNo", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"));
                TxtVoucherNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                TxtVoucherDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccountYear.Text = MdlAuto.StrAccYear;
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
                FlagG = "GJ";
                txtCodeGen.Text = Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMMdd");
                IntIncNo = SW.SWGetMaxCode1("viwJournalIncNo", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"));
                TxtVoucherNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                //TxtVoucherDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccountYear.Text = MdlAuto.StrAccYear;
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
                    FlagG = "GJ";
                    txtCodeGen.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyMMdd");
                    IntIncNo = SW.SWGetMaxCode1("viwJournalIncNo", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(SW.SWDateNow()).ToString("yyMM"));
                    TxtVoucherNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo)) + FlagG;
                }
                
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = txtCodeGen.Text + TxtVoucherNo.Text;// +'/' + TxtAccountYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("VocherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ByTo", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Debit", typeof(string)));
                DtData.Columns.Add(new DataColumn("Credit", typeof(string)));
                DtData.Columns.Add(new DataColumn("CostCenter", typeof(string)));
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
                    DRow["CostCenter"] = Convert.ToString(GrdJournal.Rows[i].Cells[5].Value);
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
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

                dt = BL.Journal(com.ToString(), TxtVoucherDate.Text, TxtAccountYear.Text, TxtVoucherNo.Text.ToString().Substring(0, 5),
                    TxtNarration.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                    DtAllocate, FlagType, txtCodeGen.Text, FlagG, Cancel, TxtCancelReason.Text);

                FlagByTo = ChkBYTO();

                FlagG = "GJ";
                DataTable dt1 = new DataTable();
                dt1 = BL.SelectGACTransaction(com.ToString(), FlagG, "Delete");

                int j = 0;
                string CreditAccount = "0";
                string DebitAccount = "0";
                string DebitAccountName = "";
                string CreditAccountName = "";
                if (ChkCancel.Checked == false)
                {
                    switch (FlagByTo)
                    {

                        case "BY":
                            for (int i = 0; i <= GrdJournal.Rows.Count - 2; i++)
                            {
                                string ByTo = GrdJournal.Rows[i].Cells[0].Value.ToString();
                                string AccCode = GrdJournal.Rows[i].Cells[1].Value.ToString();
                                string Debit = GrdJournal.Rows[i].Cells[3].Value.ToString();
                                string Credit = GrdJournal.Rows[i].Cells[4].Value.ToString();

                                // For taking the DebitEntry
                                for (j = 0; j <= GrdJournal.Rows.Count - 2; j++)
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
                                for (j = 0; j <= GrdJournal.RowCount - 2; j++)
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
                                    dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Debit, CreditAccountName, "", TxtNarration.Text, "GJ", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "", "", "", "", "Insert", "");
                                    //sql = "Insert into Tbl_GAcTransaction(VoucherNo,DbEntry,CrEntry,VoucherDate,Amount,Narration,FlagG,FlagBYTo,AccYear,VoucherDateT) values ('" + com.ToString() + "','" + AccCode + "','" + CreditAccount + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "'," + Convert.ToDouble(Debit) + ",'" + CreditAccountName+" "+strnarration + "','GJ','TO','" + TxtAccountYear.Text + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "')";
                                }
                                if (ByTo == "TO")
                                {
                                    dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Credit, DebitAccountName, "", TxtNarration.Text, "GJ", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "", "", "", "", "Insert", "");
                                    //sql = "Insert into Tbl_GAcTransaction(VoucherNo,DbEntry,CrEntry,VoucherDate,Amount,Narration,FlagG,FlagBYTo,AccYear,VoucherDateT) values ('" + com.ToString() + "','','" + AccCode + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "'," + Convert.ToDouble(Credit) + ",'" + DebitAccountName + " " + TxtNarration.Text + "','GJ','BY','" + TxtAccountYear.Text + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "')";
                                }
                            }
                            break;
                        case "TO":

                            for (int i = 0; i <= GrdJournal.Rows.Count - 2; i++)
                            {
                                string ByTo = GrdJournal.Rows[i].Cells[0].Value.ToString();
                                string AccCode = GrdJournal.Rows[i].Cells[1].Value.ToString();
                                string Debit = GrdJournal.Rows[i].Cells[3].Value.ToString();
                                string Credit = GrdJournal.Rows[i].Cells[4].Value.ToString();

                                // For taking the DebitEntry
                                for (j = 0; j <= GrdJournal.Rows.Count - 2; j++)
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
                                for (j = 0; j <= GrdJournal.RowCount - 2; j++)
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
                                    dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Debit, CreditAccountName, "", TxtNarration.Text, "GJ", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "", "", "", "", "Insert", "");
                                    //sql = "Insert into Tbl_GAcTransaction(VoucherNo,DbEntry,CrEntry,VoucherDate,Amount,Narration,FlagG,FlagBYTo,AccYear,VoucherDateT) values ('" + com.ToString() + "','" + AccCode + "','','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "'," + Convert.ToDouble(Debit) + ",'" + CreditAccountName + " " + TxtNarration.Text + "','GJ','BY','" + TxtAccountYear.Text + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "')";
                                }
                                if (ByTo == "TO")
                                {
                                    dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, AccCode, "", Credit, DebitAccountName, "", TxtNarration.Text, "GJ", "BY", TxtAccountYear.Text, "", TxtVoucherDate.Text, "", "", "", "", "Insert", "");
                                    //sql = "Insert into Tbl_GAcTransaction(VoucherNo,DbEntry,CrEntry,VoucherDate,Amount,Narration,FlagG,FlagBYTo,AccYear,VoucherDateT) values ('" + com.ToString() + "','','" + AccCode + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "'," + Convert.ToDouble(Credit) + ",'" + DebitAccountName + " " + TxtNarration.Text + "','GJ','BY','" + TxtAccountYear.Text + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "')";
                                }
                            }
                            break;
                        case "EQU":
                            {
                                DebitAccount = GrdJournal.Rows[0].Cells[1].Value.ToString();
                                CreditAccount = GrdJournal.Rows[1].Cells[1].Value.ToString();
                                string Debit = GrdJournal.Rows[0].Cells[3].Value.ToString();

                                dt = BL.GACTransaction(com.ToString(), TxtVoucherDate.Text, DebitAccount, CreditAccount, Debit, DebitAccountName, "", TxtNarration.Text, "GJ", FlagByTo, TxtAccountYear.Text, "", TxtVoucherDate.Text, "", "", "", "", "Insert", "");
                                //sql = "Insert into Tbl_GAcTransaction (VoucherNo,DbEntry,CrEntry,VoucherDate,Amount,Narration,FlagG,FlagBYTo,AccYear,VoucherDateT) values ('" + com.ToString() + "','" + Convert.ToString(DebitAccount) + "','" + Convert.ToString(CreditAccount) + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "'," + Convert.ToDouble(Debit) + ",'" + TxtNarration.Text + "','GJ','" + FlagByTo + "','" + TxtAccountYear.Text + "','" + Convert.ToDateTime(TxtVoucherDate.Text).ToString("MM/dd/yyyy") + "')";
                            }
                            break;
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
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    string voucherno = Convert.ToString(txtCodeGen.Text + TxtVoucherNo.Text);
                    SW.SWCntrlsClear(this);
                    DTP1.Enabled = true;
                    GrdJournal.Rows.Clear();
                    if (MessageBox.Show("Do you want to Print the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        SW.PrintRpt("Journal.rpt", "Tbl_JournalHt", "VocherNo", voucherno);
                    }
                   
                   
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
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
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdJournal.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    DTP1.Enabled = true;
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
                    case "Vocher":
                        SW.SWComSearch("select distinct VocherNo,VocherDate from Tbl_JournalHt where AccountYear='" + MdlAuto.StrAccYear + "'", "Vocher", "VocherNo", "VocherDate", this, "Where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ByAccount":
                        SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account", "ByAccount", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "ByAccount":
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
                            GrdJournal.CurrentRow.Cells[3].Selected = true;
                            GrdJournal.CurrentCell = GrdJournal.CurrentRow.Cells[3];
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

        private void FrmJournal_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSJournal);
                SW.SWGridColor(GrdJournal);
                SW.SWRowHeaderNo(GrdSJournal);
                SW.SWRowHeaderNo(GrdJournal);
                StrAction = "Save";
                DTP1.Enabled = true;
                FillGrid();
                SW.SWFormButtonStatus(this, "Save");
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
                    if (GrdSJournal.CurrentCell.ColumnIndex == 3)
                    {
                        FrmJournal_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP1.Enabled = false;
                        string Vou = Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value);
                        //string[] Vocher;
                        // Vocher = Vou.Split("/".ToCharArray());
                        TxtVoucherNo.Text = Vou.ToString().Substring(6);
                        //TxtAccountYear.Text = Vocher[1];
                        TxtVoucherDate.Text = Convert.ToDateTime(GrdSJournal.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable("SelectHd");
                        DisplayDtTable("SelectDt");
                        TbJournal.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSJournal.CurrentCell.ColumnIndex == 4)
                    {
                        FrmJournal_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectJournal(Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value), "Delete", "", "", "");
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

        public void DisplayHeaderTable(String Type)
        {
            try
            {
                string VoucherNo = Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value);
                dt = BL.SelectJournal(VoucherNo, "SelectHd", "", "", "");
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
                GrdJournal.Rows.Clear();
                con = SW.SwotConnection();
                con.Open();
                string SVoucherNo = Convert.ToString(GrdSJournal.CurrentRow.Cells[0].Value);
                dt = BL.SelectJournal(SVoucherNo, "SelectDt", "", "", "");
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
                        GrdJournal.Rows[i].Cells[5].Value = dt.Rows[i]["CostCenter"].ToString();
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

        private void FillGrid()
        {
            try
            {
                GrdSJournal.Rows.Clear();
                dt = BL.SelectJournal("", "FillGrid", MdlAuto.StrAccYear, "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSJournal.Rows.Add();
                        GrdSJournal.Rows[i].Cells[0].Value = dt.Rows[i]["VocherNo"].ToString();
                        GrdSJournal.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VocherDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSJournal.Rows[i].Cells[2].Value = dt.Rows[i]["Amount"].ToString();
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

        private void Grdbankrecpt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == null)
                {
                    GrdJournal.CurrentRow.Cells[1].ReadOnly = true;
                    GrdJournal.CurrentRow.Cells[2].ReadOnly = true;
                    GrdJournal.CurrentRow.Cells[3].ReadOnly = true;
                }
                else
                {
                    GrdJournal.CurrentRow.Cells[1].ReadOnly = false;
                    GrdJournal.CurrentRow.Cells[2].ReadOnly = false;
                    GrdJournal.CurrentRow.Cells[3].ReadOnly = false;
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

        private void TbJournal_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbJournal.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SWCntrlsClear(this);
                        GrdJournal.Rows.Clear();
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Journal");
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

        private void TxtSVoucherNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Vocher");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Journal");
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

        private void TxtSVoucherNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSVoucherNo.Text != "")
                {
                    dt = BL.SelectJournal(TxtSVoucherNo.Text, "TextChanged", "", "", "");
                    GrdSJournal.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSJournal.Rows.Add();
                            GrdSJournal.Rows[i].Cells[0].Value = dt.Rows[i]["VocherNo"].ToString();
                            GrdSJournal.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VocherDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdSJournal.Rows[i].Cells[2].Value = dt.Rows[i]["Amount"].ToString();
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

        private void TxtSVoucherNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSVoucherNo, LblEditF1, 0);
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Journal");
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
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSVoucherNo.Text == "")
                            {
                                dt = BL.SelectJournal("", "FromDt", "", TxtFrom.Text, TxtTo.Text);
                            }
                            else if (TxtSVoucherNo.Text != "")
                            {
                                dt = BL.SelectJournal(TxtSVoucherNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            GrdSJournal.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSJournal.Rows.Add();
                                    GrdSJournal.Rows[i].Cells[0].Value = dt.Rows[i]["VocherNo"].ToString();
                                    GrdSJournal.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VocherDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSJournal.Rows[i].Cells[2].Value = dt.Rows[i]["Amount"].ToString();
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
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSVoucherNo.Text == "")
                            {
                                dt = BL.SelectJournal("", "FromDt", "", TxtFrom.Text, TxtTo.Text);
                            }
                            else if (TxtSVoucherNo.Text != "")
                            {
                                dt = BL.SelectJournal(TxtSVoucherNo.Text, "FromDt1", "", TxtFrom.Text, TxtTo.Text);
                            }
                            GrdSJournal.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSJournal.Rows.Add();
                                    GrdSJournal.Rows[i].Cells[0].Value = dt.Rows[i]["VocherNo"].ToString();
                                    GrdSJournal.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["VocherDate"].ToString()).ToString("dd/MM/yyyy");
                                    GrdSJournal.Rows[i].Cells[2].Value = dt.Rows[i]["Amount"].ToString();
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
                    GrdJournal.CurrentRow.Cells[3].ReadOnly = true;
                    GrdJournal.CurrentRow.Cells[4].ReadOnly = false;
                }
                else if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                {
                    GrdJournal.CurrentRow.Cells[3].ReadOnly = false;
                    GrdJournal.CurrentRow.Cells[4].ReadOnly = true;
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
                    GrdJournal.CurrentRow.Cells[3].ReadOnly = true;
                    GrdJournal.CurrentRow.Cells[4].ReadOnly = true;
                }
                else if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "BY")
                {
                    GrdJournal.CurrentRow.Cells[3].ReadOnly = false;
                    GrdJournal.CurrentRow.Cells[4].ReadOnly = true;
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
                    SW.SWGridLastColRowGen(GrdJournal, 1, 13);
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

                if (GrdJournal.CurrentCell.ColumnIndex == 0)
                {
                    if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) == "B ")
                    {
                        GrdJournal.CurrentRow.Cells[0].Value = "BY";
                    }
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (Convert.ToString(GrdJournal.CurrentRow.Cells[0].Value) != "")
                    {
                        Callsearch("ByAccount");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Journal");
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

        private void GrdJournal_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdJournal);
        }

        private void GrdJournal_CellValueChanged(object sender, DataGridViewCellEventArgs e)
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
                            if (coval == "B" || coval == "B " || coval == "b " || coval == "b" || coval == "BY")
                            {
                                GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "BY";
                            }
                            else if (coval == "T " || coval == "T" || coval == "t" || coval == "t " || coval == "TO")
                            {
                                GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "TO";
                            }
                            else
                            {
                                MessageBox.Show("Valid Only BY Or TO", SW.strCompanyName);
                                GrdJournal.Rows[e.RowIndex].Cells[e.ColumnIndex].Value = "";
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
                        MessageBox.Show("Debit Not Greater Then Credit", SW.strCompanyName);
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
                    strmaxdate = SW.SWGetMaxDate("Tbl_JournalHt", "VocherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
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
            try
            {
                string strmaxdate = "";
                strmaxdate = SW.SWGetMaxDate("Tbl_JournalHt", "VocherDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtVoucherDate.Text).ToString("yyMM"), "", "");
                if (strmaxdate.ToString() != "")
                {
                    if (Convert.ToDateTime(TxtVoucherDate.Text) < Convert.ToDateTime(strmaxdate))
                    {
                        TxtVoucherDate.Text = "";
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
    }
}
