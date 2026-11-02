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
    public partial class FrmMISBRS : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        DataTable DtAllocate = new DataTable();
        double Balance;
        //double OpenBalance;
        int IncNo;
        String StrAction, StrErrorResult;

        public FrmMISBRS()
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
            IncNo = SW.SWGetMaxCode("Tbl_MISBRSHd", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            txtEntryNo.Text = Convert.ToString(String.Format("{0:D4}", IncNo));
            txtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountingYear.Text = MdlAuto.StrAccYear;
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "Account":
                    SW.SWComSearch("select distinct AccCode,AccName from Tbl_CashBank where Account='Bank A/C'", "Account", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Account":
                    txtAccountCode.Text = FrmView.listvar;
                    txtAccountName.Text = FrmView.ListSubVar;

                    break;

            }
        }

        private void DisplayAccounts()
        {




            string Sql = "";
            //double amt = 0;
            //if (txtAccountName.Text != "" && ChkAll.Checked == false)
            //{

            //    Sql = "select distinct AccCode,AccName  from Tbl_Account  where AccountCategory='" + Convert.ToString(txtAccountName.Text) + "'"; 
            //}
            //else if (ChkAll.Checked == true)
            //{
            //    Sql = "select distinct AccCode,AccName from Tbl_Account where AccountCategory in('Day To Day Expenses','Employess Expenses','Project Releated Expenses')";

            //}
            //else
            //{
            //    MessageBox.Show("Please Select Any Account Category");
            //    return;
            //}
            con = SW.SwotConnection();
            con.Open();

            cmd = new SqlCommand(Sql, con);
            TheReader = cmd.ExecuteReader();

            //int row = 0;
            if (TheReader.HasRows)
            {


                while (TheReader.Read())
                {


                }
            }
            TheReader.Close();
            con.Close();


        }
        public void ChangeRecord(String StrAction)
        {
            
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertintoTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertintoTable(StrFlagtype);
            }
        }
        private void InsertTable(String Type)
        {
            
        }
        private void InsertintoTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = txtEntryNo.Text + "/" + TxtAccountingYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Code", typeof(string)));
            DtData.Columns.Add(new DataColumn("Name", typeof(string)));
            DtData.Columns.Add(new DataColumn("BalanceAsPertheAccount", typeof(string)));
            DtData.Columns.Add(new DataColumn("ChequeissuenotPaidbytheAccount", typeof(string)));
            DtData.Columns.Add(new DataColumn("AmountDespositednotCreditedbytheAccount", typeof(string)));
            DtData.Columns.Add(new DataColumn("BalanceAsPertheAccounts", typeof(string)));
            DtData.Columns.Add(new DataColumn("SanctionalLimit", typeof(string)));
            DtData.Columns.Add(new DataColumn("AvailableLimit", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < Grdbrs.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Code"] = Convert.ToString(Grdbrs.Rows[i].Cells[0].Value);
                DRow["Name"] = Convert.ToString(Grdbrs.Rows[i].Cells[1].Value);
                DRow["BalanceAsPertheAccount"] = Convert.ToString(Grdbrs.Rows[i].Cells[2].Value);
                DRow["ChequeissuenotPaidbytheAccount"] = Convert.ToString(Grdbrs.Rows[i].Cells[3].Value);
                DRow["AmountDespositednotCreditedbytheAccount"] = Convert.ToString(Grdbrs.Rows[i].Cells[4].Value);
                DRow["BalanceAsPertheAccounts"] = Convert.ToString(Grdbrs.Rows[i].Cells[5].Value);
                DRow["SanctionalLimit"] = Convert.ToString(Grdbrs.Rows[i].Cells[6].Value);
                DRow["AvailableLimit"] = Convert.ToString(Grdbrs.Rows[i].Cells[7].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);

                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }

            dt = BL.MISBRS(com.ToString(), TxtAccountingYear.Text, txtEntryNo.Text, txtEntryDate.Text, txtAccountCode.Text, txtAccountName.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate,FlagType);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "MIS BRS");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid();
                //AutoDepartmentCode();
                DTPTo.Enabled = true;
                txtEntryNo.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                if (txtEntryNo.Text == "")
                {
                    MessageBox.Show("Project Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtEntryNo.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }

                    }

                    String strFormula = "";

                    strFormula = ("{Tbl_MISBRSHD.EntrryDate} =CDateTime(" + Convert.ToString(Convert.ToDateTime(SW.SWDateNow()).Year) + "," + Convert.ToString(Convert.ToDateTime(SW.SWDateNow()).Month) + "," + Convert.ToString(Convert.ToDateTime(SW.SWDateNow()).Day) + ",00,00,00)");

                    FrmRptView frmrep = new FrmRptView("Reports//MISBRS.rpt", strFormula, "Bt", "", "", 0, "");
                    frmrep.Show();
                   
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void calcclosingbalance()
        {
            string sql;
            string LedgerName="";
            con = SW.SwotConnection();
            con.Open();
            DataSet dsAccount = new DataSet();
            SqlDataAdapter da = new SqlDataAdapter();
            for (int i = 0; i < Grdbrs.Rows.Count - 1; i++)
            {
                dsAccount = new DataSet();
                sql = "select SchCategory,acchead,FlagCrDr,Fallsunder from Tbl_Account where acccode='" + Grdbrs.Rows[i].Cells[0].Value + "' and accyear='" + MdlAuto.StrAccYear + "'";
                da = new SqlDataAdapter(sql, con);
                da.Fill(dsAccount, "Tbl_Account");
                if (dsAccount.Tables[0].Rows.Count > 0)
                {
                    LedgerName = dsAccount.Tables[0].Rows[0]["Fallsunder"].ToString();
                }
                if ((LedgerName == "Fixed Liabilities") || (LedgerName == "Current Liabilities") || (LedgerName == "Direct Incomes") || (LedgerName == "Indirect Incomes") || (LedgerName == "Trading Income") || (LedgerName == "Capital Account") || (LedgerName == "Sales Accounts") || (LedgerName == "Loans (Liability)") || (LedgerName == "Branch/Divisions") || (LedgerName == "Suspense A/C"))
                {
                    calincome(Grdbrs.Rows[i].Cells[0].Value.ToString(),i);

                }
                else if ((LedgerName == "Fixed Assets") || (LedgerName == "Current Assets") || (LedgerName == "Direct Expenses") || (LedgerName == "Indirect Expenses") || (LedgerName == "Trading Expenses") || (LedgerName == "Investments") || (LedgerName == "Purchase Accounts") || (LedgerName == "Misc.Expenses(ASSET)"))
                {
                    calcashbank(Grdbrs.Rows[i].Cells[0].Value.ToString(),i);

                }
                con.Close();

               DataTable SelectDtData = new DataTable();
               string bCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", Grdbrs.Rows[i].Cells[0].Value.ToString());
               SelectDtData = BL.SelectBRSAmount(Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy"), "P", bCurrencyCode, Grdbrs.Rows[i].Cells[0].Value.ToString());
               if (SelectDtData.Rows.Count > 0)
               {
                   if (SelectDtData.Rows[0]["Amt"].ToString()=="")
                   {
                       Grdbrs.Rows[i].Cells[3].Value = "0";
                   }
                   else
                   {
                       Grdbrs.Rows[i].Cells[3].Value = Convert.ToDouble(SelectDtData.Rows[0]["Amt"].ToString());
                   }
               }
               else
               {
                   Grdbrs.Rows[i].Cells[3].Value = "0";
               }

                //con = SW.SwotConnection();
                //con.Open();
                
                //if (bCurrencyCode != "INR")
                //{
                //    sql = "SELECT SUM(otheramount) as Amt FROM ViwQAcBankDetails AS A,ViwQAcReconBal AS B,Tbl_GAcTransaction as C WHERE A.VoucherNo=B.VoucherNo AND A.Flag=B.Flag AND A.AccType=B.AccountType AND A.BankName=B.BankName AND A.accname=B.AccountName and A.VoucherNo=C.VoucherNo AND B.VoucherNo=C.VoucherNo AND AccountType='P' and a.BankName='" + Grdbrs.Rows[i].Cells[0].Value + "'";
                //}
                //else
                //{
                //    sql = "SELECT SUM(Amount) as Amt FROM ViwQAcBankDetails AS A,ViwQAcReconBal AS B WHERE A.VoucherNo=B.VoucherNo AND A.Flag=B.Flag AND A.AccType=B.AccountType AND A.BankName=B.BankName AND A.accname=B.AccountName AND AccountType='P' and a.BankName='" + Grdbrs.Rows[i].Cells[0].Value + "'";
                //}
                //cmd = new SqlCommand(sql, con);
                //TheReader = cmd.ExecuteReader();
                //if (TheReader.HasRows)
                //{
                //    while (TheReader.Read())
                //    {
                //        if (TheReader["Amt"].ToString() == "")
                //        {
                //            Grdbrs.Rows[i].Cells[3].Value = "0";
                //        }
                //        else
                //        {
                //            Grdbrs.Rows[i].Cells[3].Value = TheReader["Amt"].ToString();
                //        }

                //    }
                //}
                //else
                //{
                //    Grdbrs.Rows[i].Cells[3].Value = "0";
                //}
               SelectDtData = new DataTable();
               SelectDtData = BL.SelectBRSAmount(Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy"), "R", bCurrencyCode, Grdbrs.Rows[i].Cells[0].Value.ToString());
               if (SelectDtData.Rows.Count > 0)
               {
                   if (SelectDtData.Rows[0]["Amt"].ToString()=="")
                   {
                       Grdbrs.Rows[i].Cells[4].Value = "0";
                   }
                   else
                   {
                       Grdbrs.Rows[i].Cells[4].Value = Convert.ToDouble(SelectDtData.Rows[0]["Amt"].ToString());
                   }
               }
               else
               {
                   Grdbrs.Rows[i].Cells[4].Value = "0";
               }
                //con.Close();
                //con = SW.SwotConnection();
                //con.Open();
                //if (bCurrencyCode != "INR")
                //{
                //    sql = "SELECT SUM(otheramount) as Amt FROM ViwQAcBankDetails AS A,ViwQAcReconBal AS B,Tbl_GAcTransaction as C WHERE A.VoucherNo=B.VoucherNo AND A.Flag=B.Flag AND A.AccType=B.AccountType AND A.BankName=B.BankName AND A.accname=B.AccountName and A.VoucherNo=C.VoucherNo AND B.VoucherNo=C.VoucherNo AND AccountType='R' and a.BankName='" + Grdbrs.Rows[i].Cells[0].Value + "'";
                //}
                //else
                //{
                //    sql = "SELECT SUM(Amount) as Amt FROM ViwQAcBankDetails AS A,ViwQAcReconBal AS B WHERE A.VoucherNo=B.VoucherNo AND A.Flag=B.Flag AND A.AccType=B.AccountType AND A.BankName=B.BankName AND A.accname=B.AccountName AND AccountType='R' and a.BankName='" + Grdbrs.Rows[i].Cells[0].Value + "'";
                //}
                //cmd = new SqlCommand(sql, con);
                //TheReader = cmd.ExecuteReader();
                //if (TheReader.HasRows)
                //{
                //    while (TheReader.Read())
                //    {
                //        if (TheReader["Amt"].ToString() == "")
                //        {
                //            Grdbrs.Rows[i].Cells[4].Value = "0";
                //        }
                //        else
                //        {
                //            Grdbrs.Rows[i].Cells[4].Value = TheReader["Amt"].ToString();
                //        }

                //    }
                //}
                //else
                //{
                //    Grdbrs.Rows[i].Cells[4].Value = "0";
                //}
                //con.Close();

            }
            for (int i = 0; i < Grdbrs.Rows.Count - 1; i++)
            {
                //Grdbrs.Rows[i].Cells[3].Value=0;
                //Grdbrs.Rows[i].Cells[4].Value = 0;
                Grdbrs.Rows[i].Cells[5].Value = (Convert.ToDouble(Grdbrs.Rows[i].Cells[2].Value) + Convert.ToDouble(Grdbrs.Rows[i].Cells[3].Value)) - Convert.ToDouble(Grdbrs.Rows[i].Cells[4].Value);

                //if (Grdbrs.Rows[i].Cells[0].Value.ToString() == "A00043")
                //{
                //    Grdbrs.Rows[i].Cells[6].Value = 9000000;
                //    Grdbrs.Rows[i].Cells[7].Value = Convert.ToDouble(Grdbrs.Rows[i].Cells[6].Value) + Convert.ToDouble(Grdbrs.Rows[i].Cells[2].Value);
                //}

            }
        }
        public void calcashbank(string strBankCode,int irow)
        {
            double opbal; double DbAmount; double CrAmount; //double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0; 
            //OpenBalance = 0; 
           // OpenDbAmount = 0; OpenCrAmount = 0;

            opbal = Convert.ToDouble(SW.SWGet_SumQtyTwo("OpenBal", "Tbl_Account", "AccCode",strBankCode, "AccYear", MdlAuto.StrAccYear));

            string bCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", strBankCode);

            //string strsql = "";
            string FLAGCRDR = "";
            //DataSet dsOpen = new DataSet();
            //SqlDataAdapter daopen = new SqlDataAdapter();
            //strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "'";// and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            //daopen = new SqlDataAdapter(strsql, con);
            //daopen.Fill(dsOpen, "tblOpen");
            //if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            //{
            //    OpenDbAmount = 0.00;
            //}
            //else
            //{
            //    OpenDbAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            //}

            //dsOpen = new DataSet();
            //daopen = new SqlDataAdapter();
            //strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" +strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "'";// and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            //daopen = new SqlDataAdapter(strsql, con);
            //daopen.Fill(dsOpen, "tblOpen");
            //if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            //{
            //    OpenCrAmount = 0.00;
            //}
            //else
            //{
            //    OpenCrAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            //}

            FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode",strBankCode);
            //if (opbal < 0)
            //{
            //    OpenBalance = opbal - OpenDbAmount - OpenCrAmount;
            //}
            //else
            //{
            //    OpenBalance = (opbal + OpenDbAmount) - OpenCrAmount;
            //    //Balance = (OpenBalance + DbAmount) - CrAmount;
            //}


            string sql = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            if (bCurrencyCode != "INR")
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                DbAmount = 0.00;
            }
            else
            {
                DbAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }

            //DbAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "DbEntry",strBankCode, "AccYear", MdlAuto.StrAccYear));
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            if (bCurrencyCode != "INR")
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                CrAmount = 0.00;
            }
            else
            {
                CrAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }
            //CrAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "CrEntry",strBankCode, "AccYear", MdlAuto.StrAccYear));

            //if (OpenBalance < 0)
            //{
            //    Balance = OpenBalance - DbAmount - CrAmount;
            //}
            //else
            //{
            Balance = (opbal + DbAmount) - CrAmount;
            if (strBankCode == "A00043")
            {
                Grdbrs.Rows[irow].Cells[2].Value = -Balance;
            }
            else
            {
                Grdbrs.Rows[irow].Cells[2].Value = Balance;
            }
            //  Total = temp + temp1 - temp2;
            // }

            //  Balance = ((opbal) + (DbAmount)) - (CrAmount);


        }
        public void calincome(string strBankCode,int irow)
        {
            double opbal; double DbAmount; double CrAmount;// double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0; 
            //OpenBalance = 0; 
            //OpenDbAmount = 0; OpenCrAmount = 0;

            opbal = Convert.ToDouble(SW.SWGet_SumQtyTwo("OpenBal", "Tbl_Account", "AccCode", strBankCode, "AccYear", MdlAuto.StrAccYear));

            string bCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", strBankCode);

            //string strsql = "";
            string FLAGCRDR = "";

            //DataSet dsOpen = new DataSet();
            //SqlDataAdapter daopen = new SqlDataAdapter();
            //strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "'";// and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            //daopen = new SqlDataAdapter(strsql, con);
            //daopen.Fill(dsOpen, "tblOpen");
            //if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            //{
            //    OpenDbAmount = 0.00;
            //}
            //else
            //{
            //    OpenDbAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            //}

            //dsOpen = new DataSet();
            //daopen = new SqlDataAdapter();
            //strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "'";// and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            //daopen = new SqlDataAdapter(strsql, con);
            //daopen.Fill(dsOpen, "tblOpen");
            //if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            //{
            //    OpenCrAmount = 0.00;
            //}
            //else
            //{
            //    OpenCrAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            //}

            FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", strBankCode);
            //if (opbal < 0)
            //{
            //    OpenBalance = opbal - OpenDbAmount + OpenCrAmount;
            //    // OpenBalance - DbAmount + CrAmount;
            //}
            //else
            //{
            //    OpenBalance = opbal - OpenDbAmount + OpenCrAmount;
            //    //Balance = OpenBalance - DbAmount + CrAmount;
            //}
            //Total = temp - temp1 + temp2;

            string sql = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            if (bCurrencyCode != "INR")
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy") + "'";// and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                DbAmount = 0.00;
            }
            else
            {
                DbAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }
            //DbAmount =  Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "DbEntry",strBankCode, "AccYear",  MdlAuto.StrAccYear));
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            if (bCurrencyCode != "INR")
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + strBankCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate <= '" + Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy") + "'";// and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                CrAmount = 0.00;
            }
            else
            {
                CrAmount = Convert.ToDouble(dsnew.Tables[0].Rows[0]["amt"].ToString());
            }
            //CrAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "CrEntry", strBankCode, "AccYear", MdlAuto.StrAccYear));


            //if (OpenBalance < 0)
            //{
            //    Balance = OpenBalance - DbAmount - CrAmount;
            //}
            //else
            //{
            Balance = opbal - DbAmount + CrAmount;
            if (strBankCode == "A00043")
            {
                Grdbrs.Rows[irow].Cells[2].Value = -Balance;
            }
            else
            {
                Grdbrs.Rows[irow].Cells[2].Value = Balance;
            }
            //}

            //  Total = temp - temp1 + temp2;
            //Balance = opbal - DbAmount + CrAmount;

        }

        private void FrmMISBRS_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Accounts", "MIS BRS");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            CodeGen();
            SW.SWFormColor(this);
            string sql = "";
            con = SW.SwotConnection();
            con.Open();
            sql = "SELECT DISTINCT AccCode,AccName FROM TBL_CASHBANK WHERE ACCOUNT='Bank A/C' ORDER BY AccName";
            cmd = new SqlCommand(sql, con);
            TheReader = cmd.ExecuteReader();
            Grdbrs.Rows.Clear();
            Int32 inti;
            inti = 0;
            while (TheReader.Read())
            {
                Grdbrs.Rows.Add();
                Grdbrs.Rows[inti].Cells[0].Value = TheReader["AccCode"].ToString();
                Grdbrs.Rows[inti].Cells[1].Value = TheReader["AccName"].ToString();
                inti = inti + 1;
            }
            con.Close();
            calcclosingbalance();
            DTPTo.Enabled = true;
            txtEntryNo.Focus();

        }





        private void DTPTo_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtEntryDate.Text = Convert.ToDateTime(DTPTo.Text).ToString("dd/MM/yyyy");

               
                StrAction = "Save";
                SW.SWFormColor(this);
                string sql = "";
                con = SW.SwotConnection();
                con.Open();
                sql = "SELECT DISTINCT AccCode,AccName FROM TBL_CASHBANK WHERE ACCOUNT='Bank A/C' ORDER BY AccName";
                cmd = new SqlCommand(sql, con);
                TheReader = cmd.ExecuteReader();
                Grdbrs.Rows.Clear();
                Int32 inti;
                inti = 0;
                while (TheReader.Read())
                {
                    Grdbrs.Rows.Add();
                    Grdbrs.Rows[inti].Cells[0].Value = TheReader["AccCode"].ToString();
                    Grdbrs.Rows[inti].Cells[1].Value = TheReader["AccName"].ToString();
                    inti = inti + 1;
                }
                con.Close();
                calcclosingbalance();
                DTPTo.Enabled = true;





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
                DTPTo.Enabled = true;
                this.Hide();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {

            con = SW.SwotConnection();
            con.Open();
            string sql = "Delete from Tbl_MISExpenses";
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();
            //Double Pay = 0;
            //double Amt = 0;

            //for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            //{
            //    con = SW.SwotConnection();
            //    con.Open();

            //    if (Convert.ToString(GrdAccount.Rows[i].Cells[2].Value) == "")
            //    {
            //        Pay = 0.0;
            //    }
            //    else
            //    {
            //        Pay = Convert.ToDouble(GrdAccount.Rows[i].Cells[2].Value);

            //    }
            //    //Amt = 0;
            //    sql = "insert into Tbl_MISExpenses (accountcode,accountname,expenses,amount,AccountCategory) values ('" + Convert.ToString(GrdAccount.Rows[i].Cells[0].Value) + "','" + Convert.ToString(GrdAccount.Rows[i].Cells[1].Value) + "'," + Convert.ToDouble(Pay) + "," + Convert.ToDouble(Pay) + ",'" + txtAccountName.Text +"')";
            //    cmd = new SqlCommand(sql, con);
            //    cmd.ExecuteNonQuery();
            //    con.Close();
            //}


            //String strFormula = "";

            //FrmRptView FrmRptView = new FrmRptView("Reports//MISExpenses.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtEntryDate.Text).ToString("dd/MM/yyyy"), 1, "MIS Analysis Of Expenses");
            //FrmRptView.Show();

        }



        private void txtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MISBRS");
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

        private void txtAccountCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MISBRS");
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

        private void txtAccountCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MISBRS");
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

        private void tabctlAdd_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabctlAdd.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);

                    StrAction = "Save";
                    SW.SetFunctionalrights("Accounts", "MIS BRS");
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";

                        CodeGen();

                        string sql = "";
                        con = SW.SwotConnection();
                        con.Open();
                        sql = "SELECT DISTINCT AccCode,AccName FROM TBL_CASHBANK WHERE ACCOUNT='Bank A/C' ORDER BY AccName";
                        cmd = new SqlCommand(sql, con);
                        TheReader = cmd.ExecuteReader();
                        Grdbrs.Rows.Clear();
                        Int32 inti;
                        inti=0;
                        while (TheReader.Read())
                        {
                            Grdbrs.Rows.Add();
                            Grdbrs.Rows[inti].Cells[0].Value = TheReader["AccCode"].ToString();
                            Grdbrs.Rows[inti].Cells[1].Value = TheReader["AccName"].ToString();
                            inti = inti + 1;
                        }
                        con.Close();
                        calcclosingbalance();
                        //for (int i=0; i < Grdbrs.Rows.Count - 1; i++)
                        //{
                        //    //Grdbrs.Rows[i].Cells[3].Value = 0;
                        //    //Grdbrs.Rows[i].Cells[4].Value = 0;
                        //    Grdbrs.Rows[i].Cells[5].Value = Convert.ToDouble(Grdbrs.Rows[i].Cells[2].Value) - Convert.ToDouble(Grdbrs.Rows[i].Cells[3].Value) + Convert.ToDouble(Grdbrs.Rows[i].Cells[4].Value);

                        //    if (Grdbrs.Rows[i].Cells[0].Value.ToString() == "A00043")
                        //    {
                        //        Grdbrs.Rows[i].Cells[6].Value = 9000000;
                        //        Grdbrs.Rows[i].Cells[7].Value = Convert.ToDouble(Grdbrs.Rows[i].Cells[6].Value) - Convert.ToDouble(Grdbrs.Rows[i].Cells[2].Value);
                        //    }

                        //}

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
            GrdEditSupplierPO.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("SELECT EntryNo,EntrryDate,AccountCode,AccountName FROM TBL_MISBRSHD order by EntryNo", con);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                while (TheReader.Read())
                {
                    GrdEditSupplierPO.Rows.Add();
                    GrdEditSupplierPO.Rows[row].Cells[0].Value = TheReader["EntryNo"].ToString();
                    GrdEditSupplierPO.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["EntrryDate"]).ToString("dd/MM/yyyy");
                    GrdEditSupplierPO.Rows[row].Cells[2].Value = TheReader["AccountCode"].ToString();
                    GrdEditSupplierPO.Rows[row].Cells[3].Value = TheReader["AccountName"].ToString();
                    row += 1;
                }
            }
        }
        //private void txtAccBalance_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        SW.SWNumeric(txtAccBalance.Text, e);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void txtChequeIssueAmt_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        SW.SWNumeric(txtChequeIssueAmt.Text, e);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void txtAmoutDeposited_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        SW.SWNumeric(txtAmoutDeposited.Text, e);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void txtBalance_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        SW.SWNumeric(txtBalance.Text, e);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }

        //}

        //private void txtSactionalLimit_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        SW.SWNumeric(txtSactionalLimit.Text, e);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void txtAvailableLimit_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        SW.SWNumeric(txtAvailableLimit.Text, e);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }

        //}

        private void txtAccBalance_TextChanged(object sender, EventArgs e)
        {

        }
        public void DisplayHeaderTable(String Type)
        {
            //con = SW.SwotConnection();
            //con.Open();
            //string EntryNo = Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[0].Value);
            //cmd = new SqlCommand("USPS_MISBRS", con);
            //cmd.CommandType = CommandType.StoredProcedure;
            //cmd.Parameters.AddWithValue("@EntryNo", EntryNo);
            //cmd.Parameters.AddWithValue("@FlagType", "SelectHd");
            //TheReader = cmd.ExecuteReader();
            //while (TheReader.Read())
            //{

            //    txtEntryNo.Text = TheReader["EntryNo"].ToString();
            //    TxtAccountingYear.Text = TheReader["Accountyear"].ToString();
            //    txtAccountCode.Text = TheReader["AccountCode"].ToString();
            //    txtAccountName.Text = TheReader["AccountName"].ToString();
            //    txtEntryDate.Text = TheReader["EntrryDate"].ToString();
                
            //}
        }

        public void DisplayDtTable(String Type)
        {
            Grdbrs.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            string EntryNo = Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[0].Value);
            cmd = new SqlCommand("USPS_MISBRS", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@EntryNo", EntryNo);
            cmd.Parameters.AddWithValue("@FlagType", "SelectDt");
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                Grdbrs.Rows.Clear();
                while (TheReader.Read())
                {
                    Grdbrs.Rows.Add();
                    Grdbrs.Rows[row].Cells[0].Value = TheReader["Code"].ToString();
                    Grdbrs.Rows[row].Cells[1].Value = TheReader["Name"].ToString();
                    Grdbrs.Rows[row].Cells[2].Value = TheReader["BalanceAsPertheAccount"].ToString();
                    Grdbrs.Rows[row].Cells[3].Value = TheReader["ChequeissuenotPaidbytheAccount"].ToString();
                    Grdbrs.Rows[row].Cells[4].Value = TheReader["AmountDespositednotCreditedbytheAccount"].ToString();
                    Grdbrs.Rows[row].Cells[5].Value = TheReader["BalanceAsPertheAccounts"].ToString();
                    Grdbrs.Rows[row].Cells[6].Value = TheReader["SanctionalLimit"].ToString();
                    Grdbrs.Rows[row].Cells[7].Value = TheReader["AvailableLimit"].ToString();
                    row += 1;
                }
            }           
        }       

        private void GrdEditSupplierPO_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdEditSupplierPO.CurrentCell.ColumnIndex == 4)
                    {
                        FrmMISBRS_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTPTo.Enabled = false;
                        String[] Sps = Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[0].Value).Split('/');
                        txtEntryNo.Text = Sps[0];
                        TxtAccountingYear.Text = Sps[1];
                        txtEntryDate.Text = Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[1].Value);
                        txtAccountCode.Text = Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[2].Value);
                        txtAccountName.Text = Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[3].Value);
                        DisplayHeaderTable("SelectHt");
                        DisplayDtTable("SelectDt");
                        txtEntryNo.Focus();
                        tabctlAdd.SelectedTab = tabPage1;
                    }
                    else if (GrdEditSupplierPO.CurrentCell.ColumnIndex == 5)
                    {
                        FrmMISBRS_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            SW.SWCntrlsClear(this);
                            SW.SetFunctionalrights("Accounts", "MIS BRS");
                            SW.SWFormButtonStatus(this, "Save");

                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectMISBRS(Convert.ToString(GrdEditSupplierPO.CurrentRow.Cells[0].Value), "Delete");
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        
        }

        private void TxtSPurchaseOrderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MISBRS");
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
                if ((StrAction == "Save") && e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MISBRS");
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

        private void TxtSPurchaseOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MISBRS");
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

        private void TxtSPurchaseOrderNo_TextChanged(object sender, EventArgs e)
        {
            con = SW.SwotConnection();
            con.Open();
            String StrSql = "";
            
                if (TxtSPurchaseOrderNo.Text == "")
                {
                    StrSql = "select distinct EnquiryNo,CONVERT(nvarchar(20),Date,103)Date,AccountCode,AccountName from Tbl_MISBRS order by EnquiryNo Desc";
                    //Where = "";
                }
                if (TxtSPurchaseOrderNo.Text != "")
                {
                    StrSql = "select distinct EnquiryNo,CONVERT(nvarchar(20),Date,103)Date,AccountCode,AccountName from Tbl_MISBRS where EnquiryNo='" + TxtSPurchaseOrderNo.Text + "'";
                }
           
            cmd = new SqlCommand(StrSql, con);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            GrdEditSupplierPO.Rows.Clear();
            if (TheReader.HasRows)
            {
                while (TheReader.Read())
                {
                    GrdEditSupplierPO.Rows.Add();
                    GrdEditSupplierPO.Rows[row].Cells[0].Value = TheReader["EnquiryNo"].ToString();
                    GrdEditSupplierPO.Rows[row].Cells[1].Value = TheReader["Date"].ToString();
                    GrdEditSupplierPO.Rows[row].Cells[2].Value = TheReader["AccountCode"].ToString();
                    GrdEditSupplierPO.Rows[row].Cells[3].Value = TheReader["BankName"].ToString();
                    row += 1;
                }
            }
        }

        private void tabPage1_Click(object sender, EventArgs e)
        {

        }

        private void txtEntryNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void Grdbrs_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
               DataTable SelectDtData = new DataTable();
               string bCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", Grdbrs.CurrentRow.Cells[0].Value.ToString());
               SelectDtData = BL.SelectBRSBalanceDetails(Convert.ToDateTime(txtEntryDate.Text).ToString("MM/dd/yyyy"), "P", bCurrencyCode, Grdbrs.CurrentRow.Cells[0].Value.ToString());
                        
            if (Convert.ToString(Grdbrs.CurrentRow.Cells[0].Value) != "" && ((Grdbrs.CurrentCell.ColumnIndex == 3) || (Grdbrs.CurrentCell.ColumnIndex == 4)))
            {

                string strFormula = "";

                strFormula = "({tbl_ReconBalance.BankName}='" + Grdbrs.CurrentRow.Cells[0].Value + "')";
                //strFormula = ("{Tbl_ReconciliationHd.SlDate} =CDateTime(" + Convert.ToString(Convert.ToDateTime(SW.SWDateNow()).Year) + "," + Convert.ToString(Convert.ToDateTime(SW.SWDateNow()).Month) + "," + Convert.ToString(Convert.ToDateTime(SW.SWDateNow()).Day) + ",00,00,00)");

                FrmRptView frmrep = new FrmRptView("Reports//Reconst.rpt", strFormula, "Bt", "", "", 0, "");
                frmrep.Show();

            }
           
        }

        private void FrmMISBRS_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
            //try
            //{
            //    String Temp = "";
            //    Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "MIS for Bank BRS Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            //    if (Temp == "")
            //    {
            //        MdlAuto.StrUpate = "0";
            //    }
            //    else
            //    {
            //        MdlAuto.StrUpate = "1";
            //    }
            //    String Temp1 = "";
            //    Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "MIS for Bank BRS Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            //    if (Temp1 == "")
            //    {
            //        MdlAuto.StrDelete = "0";
            //    }
            //    else
            //    {
            //        MdlAuto.StrDelete = "1";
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

        private void txtAccountCode_TextChanged(object sender, EventArgs e)
        {

        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(tabctlAdd, e);
            base.OnKeyDown(e);

        }

        private void FrmMISBRS_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtEntryDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, txtEntryDate);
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