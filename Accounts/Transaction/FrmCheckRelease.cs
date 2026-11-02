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
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmCheckRelease : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtAllocate = new DataTable();
        DataTable SelectReceiptData = new DataTable();
        DataTable SelectPaymentData = new DataTable();
        String StrAction, StrErrorResult;
        int _intIncNo;   
        DataTable dt = new DataTable();
     
     

        public FrmCheckRelease()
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

        private void Watermark()
        {
            try
            {
               

                TxtSSlNo.ForeColor = Color.Gray;
                TxtSSlNo.Text = "Press F1 For Help";
                this.TxtSSlNo.Leave += new System.EventHandler(this.TxtSSlNo_Leave);
                this.TxtSSlNo.Enter += new System.EventHandler(this.TxtSSlNo_Enter);
                txtAccName.ForeColor = Color.Gray;
                txtAccName.Text = "Press F1 For Help";
                this.txtAccName.Leave += new System.EventHandler(this.txtAccName_Leave);
                this.txtAccName.Enter += new System.EventHandler(this.txtAccName_Enter);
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
            _intIncNo = SW.SWGetMaxCode("Tbl_ChequeReleaseHd", "IncNo", "", "", "", "");
            txtIncNo.Text = Convert.ToString(_intIncNo);
            TxtSlNo.Text = "RL" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
            

        }
      
        private void FrmCashPayments_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSRecon);
                FlxGrdRecon.Rows.Count = 1;
                SW.SetFunctionalrights("Accounts", "Cheque Release");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP5.Enabled = true;
                FillGrid();
                TxtAccountCode.Focus();
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                FlxGrdRecon.Cols["Receipts"].Editor = this.c1NumericEdit1;
                FlxGrdRecon.Cols["Payments"].Editor = this.c1NumericEdit1;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                SW1.DatePickerValidation(Dtp);
                Watermark();
                TxtSlDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCashPayments_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmCashPayments_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "Cheque Release");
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
                int Count = 0;
                int RowCount = FlxGrdRecon.Rows.Count;
                int j = 0, i = 0;
                while (j < RowCount - 1)
                {
                    if (Convert.ToBoolean(FlxGrdRecon[j + 1, "CheckRelease"]) != true)
                    {
                        Count = Count + 1;
                        j = j + 1;
                    }
                    else
                    {
                        j = j + 1;
                    }
                }
                if (RowCount != Count + 1)
                {
                    while (i < RowCount - 1)
                    {
                        if (Convert.ToBoolean(FlxGrdRecon[i + 1, "CheckRelease"]) != true)
                        {
                            FlxGrdRecon.Rows.Remove(FlxGrdRecon.Rows[i + 1]);
                            RowCount = FlxGrdRecon.Rows.Count;
                            SW.SWRowHeaderNocomp(FlxGrdRecon);
                        }
                        else
                        {
                            i = i + 1;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Select Any one Cheque Release");
                    FlxGrdRecon.Col = 9;
                    return;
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
                SW.SetFunctionalrights("Accounts", "Cheque Release");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SelectPaymentData.Rows.Clear();
                    SelectReceiptData.Rows.Clear();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtAllocate.Rows.Clear();
                    FlxGrdRecon.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    BtnProcess.Enabled = true ;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP5.Enabled = true;
                    TxtSlDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtAccountCode.Focus();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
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

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                txtAccCode.Clear();
                txtAccName.Clear();
                TxtSSlNo.Clear();
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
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
                    
                    case "Paidacc":
                        SW.SWComSearch("Select distinct acccode,accname from Tbl_CashBank where account='Bank A/C'", "Paidacc", "acccode", "accname", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Account":
                        SW.SWComSearch("select AccCode,AccName,AccHead from Tbl_Account ", "Account", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Recon":
                        string str1 = "select distinct DocNo,DocDate from Tbl_ChequeReleaseHd  where AccountYear='" + MdlAuto.StrAccYear + "' and DocDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (txtAccCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "AccountCode=" + "'" + txtAccCode.Text + "'";
                        }


                        SW.SWComSearch(str1, "Recon", "DocNo", "DocDate", this, "where", "Doc No", "Doc Date", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Acct":
                        string str = "select distinct AccountCode,AccountName from Tbl_ChequeReleaseHd where AccountYear='" + MdlAuto.StrAccYear + "' and DocDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (TxtSSlNo.Text != "Press F1 For Help")
                        {
                            str = str + "and" + " " + "DocNo=" + "'" + TxtSSlNo.Text + "'";
                        }
                         SW.SWComSearch(str, "Acct", "AccountCode", "AccountName", this, "where", "Account Code", "Account Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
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
                    case "Recon":
                        TxtSSlNo.Text = FrmView.listvar;
                        break;
                    case "Acct":
                        txtAccCode.Text = FrmView.listvar;
                        txtAccName.Text = FrmView.ListSubVar;
                        break;

                    case "Paidacc":
                        TxtAccountCode.Text = FrmView.listvar;
                        TxtAccountName.Text = FrmView.ListSubVar;
                        break;

                    case "Account":
                        int RowCount = FlxGrdRecon.Rows.Count;
                        int select=FlxGrdRecon.Row;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    CodeGen();
                }
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com =  TxtSlNo.Text + "/" + TxtAccountYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("DocNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("VoucherNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("VoucherDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountName", typeof(string)));
                DtData.Columns.Add(new DataColumn("ChequeNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ChequeDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("Flag", typeof(string)));
                DtData.Columns.Add(new DataColumn("Payments", typeof(string)));
                DtData.Columns.Add(new DataColumn("ChequeRelease", typeof(string)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("AccountType", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


                for (int i = 0; i < FlxGrdRecon.Rows.Count - 1; i++)
                {
                    String Approved = Convert.ToString(FlxGrdRecon[i + 1, 9]);
                    String ChkApproved;
                    if (Approved == "True")
                    {
                        ChkApproved = "1";
                    }
                    else
                    {
                        ChkApproved = "0";
                    }
                    if (ChkApproved == "1")
                    {
                        DRow = DtData.NewRow();
                        DRow["DocNo"] = Convert.ToString(com);
                        DRow["VoucherNo"] = Convert.ToString(FlxGrdRecon[i + 1, "VoucherNo"]);
                        DRow["VoucherDate"] = Convert.ToString(FlxGrdRecon[i + 1, "VoucherDate"]);
                        DRow["AccountCode"] = Convert.ToString(FlxGrdRecon[i + 1, "AccountCode"]);
                        DRow["AccountName"] = Convert.ToString(FlxGrdRecon[i + 1, "AccountName"]);
                        DRow["ChequeNo"] = Convert.ToString(FlxGrdRecon[i + 1, "ChequeNo"]);
                        DRow["ChequeDate"] = Convert.ToString(FlxGrdRecon[i + 1, "ChequeDate"]);
                        DRow["Payments"] = Convert.ToString(FlxGrdRecon[i + 1, "Payments"]);
                        DRow["ChequeRelease"] = ChkApproved;
                        DRow["Flag"] = Convert.ToString(FlxGrdRecon[i + 1, "TransactionType"]);
                        DRow["AccountType"] = Convert.ToString(FlxGrdRecon[i + 1, "AccountType"]);
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }

               
                 dt = BL.ChequeRelease(com.ToString(), TxtSlDate.Text, TxtAccountYear.Text, TxtAccountCode.Text, TxtAccountName.Text,TxtTotalReleasePay.Text,
                    TxtTotalPayments.Text,TxtPreparedBy.Text,txtIncNo.Text, SWOT_MFG.MdlAuto.StrUserName,
                     (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, FlagType);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtAllocate.Rows.Clear();
                    DtData.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SelectPaymentData.Rows.Clear();
                    SelectReceiptData.Rows.Clear();
                    FlxGrdRecon.Rows.Count = 1;
                    SW.SetFunctionalrights("Accounts", "Cheque Release");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DTP5.Enabled = true;
                 
                    TxtAccountCode.Focus();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    TxtSlDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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

        public void DisplayDtTable(String DocNo, String Type)
        {
            try
            {
                FlxGrdRecon.Rows.Count = 1;
               string SlNo = Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value);
               dt = BL.SelectCheckRelease(DocNo, Type, "", "", "", "");
                int row = dt.Rows.Count;
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                    {
                        FlxGrdRecon.Rows.Add();
                        FlxGrdRecon[y, "VoucherNo"] = dt.Rows[i]["VoucherNo"].ToString();
                        FlxGrdRecon[y, "VoucherDate"] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                        FlxGrdRecon[y, "AccountCode"] = dt.Rows[i]["AccountCode"].ToString();
                        FlxGrdRecon[y, "AccountName"] = dt.Rows[i]["AccountName"].ToString();
                        FlxGrdRecon[y, "ChequeNo"] = dt.Rows[i]["ChequeNo"].ToString();
                       if ((dt.Rows[i]["ChequeDate"].ToString() == "") || (dt.Rows[i]["ChequeDate"].ToString() == "NULL"))
                        {

                        }
                        else
                        {
                            FlxGrdRecon[i + 1, "ChequeDate"] = Convert.ToDateTime(dt.Rows[i]["ChequeDate"]).ToString("dd/MM/yyyy");
                        }
                       
                    
                        FlxGrdRecon[y, "Payments"] = dt.Rows[i]["Payments"].ToString();
                       FlxGrdRecon[y, "TransactionType"] = dt.Rows[i]["Flag"].ToString();
                        FlxGrdRecon[y, "AccountType"] = dt.Rows[i]["AccountType"].ToString();
                      
                    }
                    SW.SWRowHeaderNocomp(FlxGrdRecon);
                }
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String DocNo, String Type)
        {
            try
            {
                FlxGrdRecon.Rows.Count = 1;
                string SlNo = Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value);
                dt = BL.SelectCheckRelease(DocNo, Type, "", "", "", "");
                if (dt.Rows.Count > 0)
                {

                    txtIncNo.Text = dt.Rows[0]["IncNo"].ToString();
                    TxtSlDate.Text = Convert.ToDateTime(dt.Rows[0]["DocDate"].ToString()).ToString("dd/MM/yyyy");
                    TxtAccountYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    TxtAccountCode.Text = dt.Rows[0]["AccountCode"].ToString();
                    TxtAccountName.Text = dt.Rows[0]["AccountName"].ToString();
                    TxtTotalReleasePay.Text = dt.Rows[0]["TotalReleasePayment"].ToString();
                    TxtTotalPayments.Text = dt.Rows[0]["TotalPayments"].ToString();
                    TxtPreparedBy.Text = dt.Rows[0]["PreparedBy"].ToString();
                   
                }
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
                GrdSRecon.Rows.Clear();
                dt = BL.SelectCheckRelease("", "FillGrid", MdlAuto.StrAccYear, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSRecon.Rows.Add();
                        GrdSRecon.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                        GrdSRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["DocDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
                        GrdSRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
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
                GrdSRecon.Rows.Clear();
                dt = BL.SelectCheckRelease("", "FillGrid1", MdlAuto.StrAccYear, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSRecon.Rows.Add();
                        GrdSRecon.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                        GrdSRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["DocDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
                        GrdSRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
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


        private void TbCtrlCashReceipts_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlRecon.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {

                    }
                   
                }
                if (TbCtrlRecon.SelectedTab.Text == "Edit")
                {
                    
                    Watermark();
                    FillGrid1();
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                  
                }
                else
                {
                    
                }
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
                SW1.CheckDate(TxtFrom, TxtTo);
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
                SW1.CheckDateKeypress(TxtFrom, e);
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

                SW1.CheckDate(TxtFrom, TxtTo);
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
                SW1.CheckDate(TxtFrom, TxtTo);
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
                SW1.CheckDateKeypress(TxtTo, e);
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
                               // TxtFrom.Text = "";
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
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
                            //TxtTo.Text = "";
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

        private void CmbSelect_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbSelect_KeyDown(object sender, KeyEventArgs e)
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

      

     
        

        private void SubTotal()
        {
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSlDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
                //CodeGennew();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSlNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Recon");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckRelease");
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

        private void TxtSSlNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtSSlNo.Text == "Press F1 For Help")
                {
                    TxtSSlNo.Text = "";
                    TxtSSlNo.ForeColor = Color.Black;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSlNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Recon");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckRelease");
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

        private void TxtSSlNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Recon");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckRelease");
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

        private void TxtSSlNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtSSlNo.Text.Length == 0)
                {
                    TxtSSlNo.Text = "Press F1 For Help";
                    TxtSSlNo.ForeColor = Color.LightGray;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSlNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Paidacc");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckRelease");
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

        private void TxtAccountCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblReceivedHelp.Visible = true;
                }
             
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
                        if (BtnSubmit.Text == "&Submit")
                        {
                            Callsearch("Paidacc");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckRelease");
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

        private void TxtAccountCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Paidacc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckRelease");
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

        private void TxtAccountCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblReceivedHelp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

      
        private void TxtTotalPayments_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtTotalPayments.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

     

        private void GrdRecon_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void GrdRecon_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
        }

        private void GrdRecon_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
          
           
        }

        private void GrdSRecon_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSRecon);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSRecon_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSRecon);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSRecon_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSRecon.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Accounts", "Cheque Release");
                        //FrmCheckRelease_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP5.Enabled = false;
                        string sp = (Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtSlNo.Text = sps[0].ToString();
                        TxtAccountYear.Text = sps[1].ToString();
                       TxtSlDate.Text = Convert.ToString(GrdSRecon.CurrentRow.Cells[1].Value);
                        DisplayHeaderTable(Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value), "SelectDt");
                       Column checkboxCol = FlxGrdRecon.Cols["CheckRelease"];
                        checkboxCol.DataType = typeof(Boolean);
                        checkboxCol.Width = 120;
                        BtnProcess.Enabled = false;
                        TbCtrlRecon.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSRecon.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Accounts", "Cheque Release");
                        //FrmCheckRelease_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectCheckRelease(Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value), "Delete", "", "", "", "");
                            //DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value), "GSP", "Delete");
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
                            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                            TxtPreparedBy.Text = MdlAuto.StrUserName;
                            TxtSlDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                            TxtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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

        private void LoadData()
        {
            if (TxtAccountCode.Text == "" || TxtAccountName.Text == "")
            {
                MessageBox.Show("Select Account Code & Account Name", SW.strCompanyName);
                TxtAccountCode.Focus();
                return;
            }
            if (TxtSlDate.Text == "")
            {
                MessageBox.Show("Select Doc Date", SW.strCompanyName);
                TxtSlDate.Focus();
                return;
            }
            Column checkboxCol = FlxGrdRecon.Cols["CheckRelease"];
            checkboxCol.DataType = typeof(Boolean);
            checkboxCol.Width = 120;

            DataTable ds1 = new DataTable();
            dt = BL.SelectCheckRelease(TxtAccountCode.Text, "BtnProcess",MdlAuto.StrAccYear, TxtSlDate.Text, "", "");

            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                for (int i = 0, y = FlxGrdRecon.Rows.Count ; i < dt.Rows.Count; i++, y++)
                {
                    FlxGrdRecon.Rows.Add();
                    FlxGrdRecon[y, "VoucherNo"] = dt.Rows[i]["VoucherNo"].ToString();
                    FlxGrdRecon[y, "VoucherDate"] = Convert.ToDateTime(dt.Rows[i]["VoucherDate"]).ToString("dd/MM/yyyy");
                    FlxGrdRecon[y, "AccountCode"] = dt.Rows[i]["AccountName"].ToString();
                    FlxGrdRecon[y, "AccountName"] = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", dt.Rows[i]["AccountName"].ToString());
                    FlxGrdRecon[y, "ChequeNo"] = dt.Rows[i]["ChequeNo"].ToString();
                    if (dt.Rows[i]["Flag"].ToString() == "BP")
                    {
                        if (SW.SWGet_Name("ChequeDate", "Tbl_BankPaymentHt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString()) != "")
                        {
                            FlxGrdRecon[y, "ChequeDate"] = Convert.ToDateTime(SW.SWGet_Name("ChequeDate", "Tbl_BankPaymentHt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString())).ToString("dd/MM/yyyy");
                        }
                    }
                    if (dt.Rows[i]["VoucherNo"].ToString().Length <= 4)
                    {
                        FlxGrdRecon[y, "ChequeDate"] = Convert.ToDateTime(SW.SWGet_Name("ChequeDate", "Tbl_BRSOpenDt", "VoucherNo", dt.Rows[i]["VoucherNo"].ToString())).ToString("dd/MM/yyyy");
                    }
                    FlxGrdRecon[y, "TransactionType"] = dt.Rows[i]["Flag"].ToString();
                    FlxGrdRecon[y, "AccountType"] = dt.Rows[i]["AccountType"].ToString();

                    DataTable SelectDtData2 = new DataTable();
                    DataTable ReceiptPaymentDT = new DataTable();
                    ReceiptPaymentDT = BL.SelectReconciliationProcess("CheckReleaseDt", dt.Rows[i]["VoucherNo"].ToString(), dt.Rows[i]["Flag"].ToString(), dt.Rows[i]["AccountType"].ToString(), TxtAccountCode.Text, dt.Rows[i]["AccountName"].ToString());
                    if (ReceiptPaymentDT.Rows.Count > 0)
                    {
                        for (int j = 0; j < ReceiptPaymentDT.Rows.Count; j++)
                        {
                            if (dt.Rows[i]["AccountType"].ToString() == "R")
                            {
                                FlxGrdRecon[y, "Receipts"] = ReceiptPaymentDT.Rows[j]["Amount"].ToString();
                                if (FlxGrdRecon[y, "Receipts"] == null)
                                {
                                    FlxGrdRecon[y, "Receipts" ] = 0;
                                }
                            }
                            else
                            {
                                FlxGrdRecon[y, "Payments"] = ReceiptPaymentDT.Rows[j]["Amount"].ToString();
                                if (FlxGrdRecon[y, "Payments"] == null)
                                {
                                    FlxGrdRecon[y, "Payments"] = 0;
                                }
                            }
                        }
                    }
                }
                SW.SWRowHeaderNoComp(FlxGrdRecon);
               
               
            }
            else
            {
             
                MessageBox.Show("No Records", SW.strCompanyName);
                return;
            }

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    FlxGrdRecon.Rows.Count = 1;
                    LoadData();
                    CalculateTotal();
                    MessageBox.Show("Process Completed", SW.strCompanyName);
                }
             }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        
     
     private void FrmCheckRelease_Activated(object sender, EventArgs e)
        {
           
                    MdlAuto.StrUpate = "0";
                    MdlAuto.StrDelete = "1";
       }

        private void txtPreviousDayBalance_KeyPress(object sender, KeyPressEventArgs e)
        {
         
        }

        private void GrdRecon_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
           
        }

        private void GrdRecon_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
        }

        private void Fill()
        {
            try
            {
                dt = BL.SelectCheckRelease(TxtSSlNo.Text, "TextChanged", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, txtAccCode.Text);
                GrdSRecon.Rows.Clear();

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSRecon.Rows.Add();
                    GrdSRecon.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdSRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["DocDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdSRecon.Rows[i].Cells[2].Value = dt.Rows[i]["AccountCode"].ToString();
                    GrdSRecon.Rows[i].Cells[3].Value = dt.Rows[i]["AccountName"].ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAccName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Acct");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckRelease");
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

        private void txtAccName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (txtAccName.Text == "Press F1 For Help")
                {
                    txtAccName.Text = "";
                    txtAccName.ForeColor = Color.Black;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAccName_Leave(object sender, EventArgs e)
        {
            try
            {
                if (txtAccName.Text.Length == 0)
                {
                    txtAccName.Text = "Press F1 For Help";
                    txtAccName.ForeColor = Color.LightGray;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAccName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Acct");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckRelease");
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

        private void txtAccName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Acct");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckRelease");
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

        private void Emp()
        {
            try
            {
                if (TxtSSlNo.Text == "Press F1 For Help")
                {
                    TxtSSlNo.Text = "";
                }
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
                if (TxtSSlNo.Text == "")
                {
                    TxtSSlNo.ForeColor = Color.Gray;
                    TxtSSlNo.Text = "Press F1 For Help";
                    this.TxtSSlNo.Leave += new System.EventHandler(this.TxtSSlNo_Leave);
                    this.TxtSSlNo.Enter += new System.EventHandler(this.TxtSSlNo_Enter);

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnEditProcess_Click(object sender, EventArgs e)
        {
            Emp();
            Fill();
            Emp1();
        }

        private void CalculateTotal()
        {

             Double totreceipts, totpayments;
                Double receipts, Payments;
                totreceipts = 0; totpayments = 0;

                for (int i = 0; i < FlxGrdRecon.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(FlxGrdRecon[i + 1, "Payments"]) != "")
                            {
                                Payments = Convert.ToDouble(FlxGrdRecon[i + 1, "Payments"]);
                                totpayments = totpayments + Convert.ToDouble(Payments);
                            }
                        
                  String Approved = Convert.ToString(FlxGrdRecon[i + 1, 9]);
              
                if (Approved == "True")
                {
                       if (Convert.ToString(FlxGrdRecon[i + 1, "Payments"]) != "")
                            {
                                receipts = Convert.ToDouble(FlxGrdRecon[i + 1, "Payments"]);
                                totreceipts = totreceipts + Convert.ToDouble(receipts);
                            }
                        }

                   
                }
               
                TxtTotalPayments.Text = Math.Round(totpayments,2).ToString();
                TxtTotalReleasePay.Text = Math.Round(totreceipts, 2).ToString();



        }

      
      

     

        private void TxtSlDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtSlDate);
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

      

     

        private void TxtSlDate_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                try
                {

                    if (TxtSlDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSlDate.Text);
                        TxtSlDate.Clear();
                    }
                    else
                    {
                        if (SW1.ValidateLeafYear(TxtSlDate) == false)
                        {
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtSlDate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                MessageBox.Show("Doc Date Should be Within the Accounting Year", SW.strCompanyName);
                                TxtSlDate.Clear();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Invalid date");
                        }
                    }

                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
        }

        private void FlxGrdRecon_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlxGrdRecon.Cols["Receipts"].Editor = this.c1NumericEdit1;
            FlxGrdRecon.Cols["Payments"].Editor = this.c1NumericEdit1;
        }

        private void FlxGrdRecon_Click(object sender, EventArgs e)
        {

        }

        private void FlxGrdRecon_CellChecked(object sender, RowColEventArgs e)
        {
            if (FlxGrdRecon.ColSel == 9)
            {
                CalculateTotal();
            }
        }

        private void TxtPreparedBy_DoubleClick(object sender, EventArgs e)
        {
           
        }

        private void Dtp_ValueChanged(object sender, EventArgs e)
        {
            TxtSlDate.Text = Convert.ToDateTime(Dtp.Text).ToString("dd/MM/yyyy");
            
        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < FlxGrdRecon.Rows.Count - 1; i++)
                {
                    FlxGrdRecon.Cols[9].Caption = "Check Release";
                    FlxGrdRecon[i + 1, 9] = true;
                    CalculateTotal();
                }
            }
            else
            {
                for (int i = 0; i < FlxGrdRecon.Rows.Count - 1; i++)
                {
                    FlxGrdRecon.Cols[9].Caption = "Check Release";
                    FlxGrdRecon[i + 1, 9] = false;
                    CalculateTotal();
                }
            }
        }

        private void txtAccCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void FlxGrdRecon_BeforeEdit(object sender, RowColEventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                e.Cancel = true;
            }
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlRecon, e);
            base.OnKeyDown(e);
        }
      
    }
}
