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
    public partial class FrmMISExpenses : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        double Balance;
        double OpenBalance;

        public FrmMISExpenses()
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






        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                
                case "Account":
                    SW.SWComSearch("select distinct AccountCategory from Tbl_Account where AccountCategory in('Day To Day Expenses','Employess Expenses','Project Releated Expenses')", "Account", "AccountCategory", "", this, "where", "Account Category", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                
            }
        }



        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Account":
                    txtAccCategory.Text = FrmView.listvar;
                    GrdAccount.Rows.Clear();
                    ChkAll.Checked = false;

                    if ((txtdtfrom.Text == "") || (txtdtto.Text == ""))
                    {
                        MessageBox.Show("From Date or To Date Should Not be Empty");
                        return;

                    }
                    else
                    {

                        //progressBar1.Value = 0;
                        //progressBar1.Visible = true;
                        //progressBar1.Maximum = 50000;
                        //progressBar1.Step = 1;
                        //for (int j = 0; j < 50000; j++)
                        //{
                        //    progressBar1.PerformStep();
                        //}
                        
                        //DisplayAccounts();

                        //progressBar1.Visible = false;
                    
                    }

                    break;
                
            }
        }

        private void txtAccCategory_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (txtdtfrom.Text != "" && txtdtto.Text != "")
                        {
                            Callsearch("Account");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MISExpenses");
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

        private void txtAccCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (txtdtfrom.Text != "" && txtdtto.Text != "")
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MISExpenses");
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

        private void txtAccCategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (txtdtfrom.Text != "" && txtdtto.Text != "")
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MISExpenses");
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



        private void DisplayAccounts()
        {


            
            
            string Sql = "";
            double amt = 0;
            if (txtAccCategory.Text != "" && ChkAll.Checked == false)
            {
             
                Sql = "select distinct AccCode,AccName  from Tbl_Account  where AccountCategory='" + Convert.ToString(txtAccCategory.Text) + "'"; 
            }
            else if (ChkAll.Checked == true)
            {
                Sql = "select distinct AccCode,AccName from Tbl_Account where AccountCategory in('Day To Day Expenses','Employess Expenses','Project Releated Expenses')";

            }
            else
            {
                MessageBox.Show("Please Select Any Account Category");
                return;
            }
            con = SW.SwotConnection();
            con.Open();
            GrdAccount.Rows.Clear();
            cmd = new SqlCommand(Sql, con);
            TheReader = cmd.ExecuteReader();

            
            progressBar1.Value = 0;
            progressBar1.Visible = true;
            progressBar1.Style = ProgressBarStyle.Blocks;
            progressBar1.Maximum = 200;
            progressBar1.Step = 1;
            //for (int j = 0; j < 50000; j++)
            //{
            //    progressBar1.PerformStep();
            //}

           int row = 0;
           if (TheReader.HasRows)
           {
               GrdAccount.Rows.Clear();

               while (TheReader.Read())
               {
                   GrdAccount.Rows.Add();
                   GrdAccount.Rows[row].Cells[0].Value = TheReader["AccCode"].ToString();
                   GrdAccount.Rows[row].Cells[1].Value = TheReader["AccName"].ToString();
                   ShowLedger(TheReader["AccCode"].ToString(), 1);

                   amt = Convert.ToDouble(SW.SWGetTblFld("Amount", "tbl_ACledgerMIS", "Particulars", "Closing Balance", "", "", "", ""));
                   if (amt < 0)
                   {
                       amt = (amt * -1);
                   }

                   GrdAccount.Rows[row].Cells[2].Value = amt.ToString();
                   progressBar1.PerformStep();
                   row += 1;

               }
           }
           TheReader.Close();
           con.Close();
           progressBar1.Visible = false;
            
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if ((txtdtfrom.Text == "") || (txtdtto.Text == ""))
            {
                MessageBox.Show("From Date or To Date Should Not be Empty");
                return;

            }
            else
            {

                DisplayAccounts();
            }
        }



        private void ShowLedger(String AccountCode,int Flag)
        {
            if (AccountCode != "")
            {

                string sql = "";
                string LedgerName = "";
                sql = "delete from tbl_ACledgerMIS";
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
                con.Close();

                con = SW.SwotConnection();
                con.Open();
                DataSet dsAccount = new DataSet();
                SqlDataAdapter da = new SqlDataAdapter();
                sql = "select SchCategory,acchead,FlagCrDr,Fallsunder from Tbl_Account where acccode='" + AccountCode + "' and accyear='" + MdlAuto.StrAccYear + "'";
                da = new SqlDataAdapter(sql, con);
                da.Fill(dsAccount, "Tbl_Account");
                if (dsAccount.Tables[0].Rows.Count > 0)
                {
                    LedgerName = dsAccount.Tables[0].Rows[0]["Fallsunder"].ToString();
                }
                if ((LedgerName == "Fixed Liabilities") || (LedgerName == "Current Liabilities") || (LedgerName == "Direct Incomes") || (LedgerName == "Indirect Incomes") || (LedgerName == "Trading Income") || (LedgerName == "Investments"))
                {
                    //if (ChkOpen.Checked == true)
                    //{
                        calincome(AccountCode);
                    //}
                    transfertotable(AccountCode);
                }
                else if ((LedgerName == "Fixed Assets") || (LedgerName == "Current Assets") || (LedgerName == "Direct Expenses") || (LedgerName == "Indirect Expenses") || (LedgerName == "Trading Expenses"))
                {
                    //if (ChkOpen.Checked == true)
                    //{
                        calcashbank(AccountCode);
                    //}
                    transfertotable(AccountCode);
                }
                con.Close();
                String strFormula = "";

                if (Flag == 0)
                {
                    FrmRptView FrmRptView = new FrmRptView("Reports//Ledgermis.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), 1, "Ledger");
                    FrmRptView.Show();
                }

            }
        }


        public void calcashbank(string LedgerCode)
        {
            double opbal; double DbAmount; double CrAmount; double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0; OpenBalance = 0; OpenDbAmount = 0; OpenCrAmount = 0;

            opbal = Convert.ToDouble(SW.SWGet_SumQtyTwo("OpenBal", "Tbl_Account", "AccCode", LedgerCode, "AccYear", MdlAuto.StrAccYear));


            string strsql = "";
            string FLAGCRDR = "";
            DataSet dsOpen = new DataSet();
            SqlDataAdapter daopen = new SqlDataAdapter();
            strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "'";
            daopen = new SqlDataAdapter(strsql, con);
            daopen.Fill(dsOpen, "tblOpen");
            if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                OpenDbAmount = 0.00;
            }
            else
            {
                OpenDbAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            }

            dsOpen = new DataSet();
            daopen = new SqlDataAdapter();
            strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "'";
            daopen = new SqlDataAdapter(strsql, con);
            daopen.Fill(dsOpen, "tblOpen");
            if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                OpenCrAmount = 0.00;
            }
            else
            {
                OpenCrAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            }

            FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", LedgerCode);
            if (opbal < 0)
            {
                OpenBalance = opbal - OpenDbAmount - OpenCrAmount;
            }
            else
            {
                OpenBalance = opbal + OpenDbAmount - OpenCrAmount;
            }


            string sql = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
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

            //DbAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "DbEntry", TxtAccountCode.Text, "AccYear", MdlAuto.StrAccYear));
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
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
            //CrAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "CrEntry", TxtAccountCode.Text, "AccYear", MdlAuto.StrAccYear));

            //if (OpenBalance < 0)
            //{
            //    Balance = OpenBalance - DbAmount - CrAmount;
            //}
            //else
            //{
            if (ChkOpen.Checked == true)
            {
                Balance = (OpenBalance + DbAmount) - CrAmount;
            }
            else
            {
                Balance = DbAmount - CrAmount;
            }
            //  Total = temp + temp1 - temp2;
            // }

            //  Balance = ((opbal) + (DbAmount)) - (CrAmount);


        }
        public void calincome(String LedgerCode)
        {
            double opbal; double DbAmount; double CrAmount; double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0; OpenBalance = 0; OpenDbAmount = 0; OpenCrAmount = 0;

            opbal = Convert.ToDouble(SW.SWGet_SumQtyTwo("OpenBal", "Tbl_Account", "AccCode", LedgerCode, "AccYear", MdlAuto.StrAccYear));

            string strsql = "";
            string FLAGCRDR = "";

            DataSet dsOpen = new DataSet();
            SqlDataAdapter daopen = new SqlDataAdapter();
            strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "'";
            daopen = new SqlDataAdapter(strsql, con);
            daopen.Fill(dsOpen, "tblOpen");
            if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                OpenDbAmount = 0.00;
            }
            else
            {
                OpenDbAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            }

            dsOpen = new DataSet();
            daopen = new SqlDataAdapter();
            strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "'";
            daopen = new SqlDataAdapter(strsql, con);
            daopen.Fill(dsOpen, "tblOpen");
            if (dsOpen.Tables[0].Rows[0]["amt"].ToString() == "")
            {
                OpenCrAmount = 0.00;
            }
            else
            {
                OpenCrAmount = Convert.ToDouble(dsOpen.Tables[0].Rows[0]["amt"].ToString());
            }

            FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", LedgerCode);
            if (opbal < 0)
            {
                
                OpenBalance = opbal - OpenDbAmount + OpenCrAmount;
            }
            else
            {
                OpenBalance = opbal - OpenDbAmount + OpenCrAmount;
            }
            //Total = temp - temp1 + temp2;

            string sql = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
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
            //DbAmount =  Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "DbEntry",TxtAccountCode.Text, "AccYear",  MdlAuto.StrAccYear));
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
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
            //CrAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "CrEntry", TxtAccountCode.Text, "AccYear", MdlAuto.StrAccYear));


            //if (OpenBalance < 0)
            //{
            //    Balance = OpenBalance - DbAmount - CrAmount;
            //}
            //else
            //{
            if (ChkOpen.Checked == true)
            {
                Balance = OpenBalance - DbAmount + CrAmount;
            }
            else
            {
                Balance =  DbAmount - CrAmount;
            }
            //}

            //  Total = temp - temp1 + temp2;
            //Balance = opbal - DbAmount + CrAmount;

        }
        public void transfertotable(string LedgerCode)
        {
            string AccType = "";
            string sql = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            if (ChkOpen.Checked == true)
            {
                sql = "Select openbal,opendate,schcategory,accname,FallsUnder from Tbl_Account where AccCode='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "'";
                da1 = new SqlDataAdapter(sql, con);
                da1.Fill(dsnew, "Tbl_Account");
                if (dsnew.Tables[0].Rows.Count > 0)
                {
                    if ((dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Current Liabilities") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Fixed Liabilities") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Direct Incomes") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Indirect Incomes") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Trading Income"))
                    {
                        //TxtAccountCode.Text + " - " + dsnew.Tables[0].Rows[0]["accname"].ToString();
                        AccType = LedgerCode+" - "+ dsnew.Tables[0].Rows[0]["accname"].ToString();
                        //sql = "insert into tbl_ACledgerMIS(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(dsnew.Tables[0].Rows[0]["opendate"].ToString()).ToString("MM/dd/yyyy") + "','" + AccType + "','C',2,'Opening Balance','" + TxtAccountCode.Text + "S" + "',0)";
                        sql = "insert into tbl_ACledgerMIS(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "','" + AccType + "','C',2,'Opening Balance','" + LedgerCode + "S" + "',0)";
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                    }
                    else if ((dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Current Assets") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Fixed Assets") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Direct Expenses") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Indirect Expenses") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Trading Expenses"))
                    {
                        AccType = LedgerCode + " - " + dsnew.Tables[0].Rows[0]["accname"].ToString();
                        //sql = "insert into tbl_ACledgerMIS(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(dsnew.Tables[0].Rows[0]["opendate"].ToString()).ToString("MM/dd/yyyy") + "','" + AccType + "','D',2,'Opening Balance','" + TxtAccountCode.Text + "S" + "',0)";
                        sql = "insert into tbl_ACledgerMIS(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "','" + AccType + "','D',2,'Opening Balance','" + LedgerCode + "S" + "',0)";
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                    }

                }
            }
            AccType = LedgerCode + " - " + SW.SWGet_Name("AccName", "Tbl_Account", "accCode", LedgerCode); 
            int intcnt = 0;
            DataSet ds1 = new DataSet();
            SqlDataAdapter da2 = new SqlDataAdapter();
            sql = "select dbentry,Amount,VoucherDate,narration,VoucherNo,(case when ChequeNo=null then'' else ChequeNo end)ChequeNo,FlagG,voucherdateT,datepos,saleshd from Tbl_GAcTransaction where crentry='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
            da2 = new SqlDataAdapter(sql, con);
            da2.Fill(ds1, "Tbl_Account");
            intcnt = ds1.Tables[0].Rows.Count;
            string strAccname = "";
            for (int intinc = 0; intinc < intcnt; intinc++)
            {
                strAccname = SW.SWGet_Name("AccName", "Tbl_Account", "accCode", ds1.Tables[0].Rows[intinc]["dbentry"].ToString());
                string strflagg = "";
                if (ds1.Tables[0].Rows[intinc].ItemArray[5].Equals(DBNull.Value))
                {
                    strflagg = "";
                }
                else
                {
                    strflagg = ds1.Tables[0].Rows[intinc].ItemArray[5].ToString();
                }
                sql = "insert into tbl_ACledgerMIS (acccode,particulars, amount,  dat, acctype, flagdc,narration,VOucherNo,FlagG,saleshd,accname,ledno ) values ('" + ds1.Tables[0].Rows[intinc].ItemArray[0] + "','" + strAccname + "'," + Math.Abs(Convert.ToDouble(ds1.Tables[0].Rows[intinc].ItemArray[1])) + ",'" + Convert.ToDateTime(ds1.Tables[0].Rows[intinc].ItemArray[2]).ToString("MM/dd/yyyy") + "','" + (AccType.ToString().ToUpper()) + "','C','" + ds1.Tables[0].Rows[intinc].ItemArray[3] + "','" + ds1.Tables[0].Rows[intinc].ItemArray[4] + "','" + strflagg + "','" + strflagg + "','" + strAccname + "','" + LedgerCode + "S" + "')";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
            }
            ds1 = new DataSet();
            sql = "select crentry,Amount,VoucherDate,narration,VoucherNo,(case when ChequeNo=null then'' else ChequeNo end)ChequeNo,FlagG,voucherdateT,datepos,saleshd from Tbl_GAcTransaction where dbentry='" + (LedgerCode) + "' And AccYear='" + MdlAuto.StrAccYear + "'and voucherdate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(ds1, "Tbl_Account");
            intcnt = ds1.Tables[0].Rows.Count;
            for (int intinc = 0; intinc < intcnt; intinc++)
            {
                string strflagg = "";
                if (ds1.Tables[0].Rows[intinc].ItemArray[5].Equals(DBNull.Value))
                {
                    strflagg = "";
                }
                else
                {
                    strflagg = ds1.Tables[0].Rows[intinc].ItemArray[5].ToString();
                }
                strAccname = SW.SWGet_Name("AccName", "Tbl_Account", "accCode", ds1.Tables[0].Rows[intinc]["crentry"].ToString());
                sql = "insert into tbl_ACledgerMIS (acccode,particulars, amount,  dat, acctype, flagdc,narration,VOucherNo,FlagG,saleshd,accname,ledno ) values ('" + ds1.Tables[0].Rows[intinc].ItemArray[0] + "','" + strAccname + "'," + Math.Abs(Convert.ToDouble(ds1.Tables[0].Rows[intinc].ItemArray[1].ToString())) + ",'" + Convert.ToDateTime(ds1.Tables[0].Rows[intinc].ItemArray[2]).ToString("MM/dd/yyyy") + "','" + AccType.ToString().ToUpper() + "','D','" + ds1.Tables[0].Rows[intinc].ItemArray[3] + "','" + ds1.Tables[0].Rows[intinc].ItemArray[4] + "','" + strflagg + "','" + strflagg + "','" + strAccname + "','" + LedgerCode + "S" + "')";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
            }
            //if (ChkOpen.Checked == true)
            //{
                clbal(LedgerCode);
            //}
        }
        public void clbal(string LedgerCode)
        {
            string ledgername;
            string sql;
            DataSet ds = new DataSet();
            SqlDataAdapter da = new SqlDataAdapter();
            sql = "select schcategory,AccName,FallsUnder from Tbl_Account where AccCode='" + LedgerCode + "' And AccYear='" + MdlAuto.StrAccYear + "'";
            da = new SqlDataAdapter(sql, con);
            da.Fill(ds, "Tbl_Account");
            if (ds.Tables[0].Rows.Count > 0)
            {
                ledgername = ds.Tables[0].Rows[0].ItemArray[2].ToString();
                if ((ledgername == "Current Liabilities") || (ledgername == "Fixed Liabilities") || (ledgername == "Direct Incomes") || (ledgername == "Indirect Incomes") || (ledgername == "Trading Income") || (ledgername == "Investments"))
                {
                    sql = "insert into tbl_ACledgerMIS (acccode,particulars, amount,  dat, acctype, flagdc,datT,accname,saleshd,ledno ) values ('Closing Balance','Closing Balance'," + Balance + ",'" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "','" + ds.Tables[0].Rows[0].ItemArray[1].ToString() + "','D','" + Convert.ToDateTime(DateTime.Now.ToString()).ToString("MM/dd/yyyy") + "','" + LedgerCode + "','" + LedgerCode + "S" + "','Z30000')";
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                }
                else if ((ledgername == "Current Assets") || (ledgername == "Fixed Assets") || (ledgername == "Indirect Expenses") || (ledgername == "Direct Expenses") || (ledgername == "Trading Expenses"))
                {
                    sql = "insert into tbl_ACledgerMIS (acccode,particulars, amount,  dat, acctype, flagdc,datT ,accname,saleshd,ledno) values ('Closing Balance','Closing Balance'," + Balance + ",'" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "','" + ds.Tables[0].Rows[0].ItemArray[1].ToString() + "','C','" + Convert.ToDateTime(DateTime.Now).ToString("MM/dd/yyyy") + "','" + LedgerCode + "','" + LedgerCode + "S" + "','Z30000')";
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                }
            }
        }

      



        private void FrmMISExpenses_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWGridColor(GrdAccount);
            SW.SWRowHeaderNo(GrdAccount);
            txtdtfrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txtdtto.Text = Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTPFrom_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtdtfrom.Text = Convert.ToDateTime(DTPFrom.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTPTo_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtdtto.Text = Convert.ToDateTime(DTPTo.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccount_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "" && GrdAccount.CurrentCell.ColumnIndex == 0)
            {

                ShowLedger(Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value),0);
            }
        }

        private void GrdAccount_DoubleClick(object sender, EventArgs e)
        {
            if (Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value) != "" && GrdAccount.CurrentCell.ColumnIndex == 0)
            {

                ShowLedger(Convert.ToString(GrdAccount.CurrentRow.Cells[0].Value),0);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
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

            if (Convert.ToString(GrdAccount.Rows[0].Cells[0].Value) == "" )
            {
                MessageBox.Show("Please Select Any Account Category");
                return;
            }


            con = SW.SwotConnection();
            con.Open();
            string sql = "Delete from Tbl_MISExpenses";
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();
            Double Pay = 0;
            //double Amt = 0;

            for (int i = 0; i < GrdAccount.RowCount - 1; i++)
            {
                con = SW.SwotConnection();
                con.Open();

                if (Convert.ToString(GrdAccount.Rows[i].Cells[2].Value) == "")
                {
                    Pay = 0.0;
                }
                else
                {
                    Pay = Convert.ToDouble(GrdAccount.Rows[i].Cells[2].Value);
                
                }
                //Amt = 0;
                sql = "insert into Tbl_MISExpenses (accountcode,accountname,expenses,amount,AccountCategory) values ('" + Convert.ToString(GrdAccount.Rows[i].Cells[0].Value) + "','" + Convert.ToString(GrdAccount.Rows[i].Cells[1].Value) + "'," + Convert.ToDouble(Pay) + "," + Convert.ToDouble(Pay) + ",'" + txtAccCategory.Text +"')";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
                con.Close();
            }


            String strFormula = "";

            FrmRptView FrmRptView = new FrmRptView("Reports//MISExpenses.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), 1, "MIS Analysis Of Expenses");
            FrmRptView.Show();
        
        }

        private void ChkAll_Click(object sender, EventArgs e)
        {
            if (ChkAll.Checked == true)
            {
                txtAccCategory.Clear();
                GrdAccount.Rows.Clear();
            }
        }

        private void ChkAll_MouseClick(object sender, MouseEventArgs e)
        {
            if (ChkAll.Checked == true)
            {
                txtAccCategory.Clear();
                GrdAccount.Rows.Clear();
                if ((txtdtfrom.Text == "") || (txtdtto.Text == ""))
                {
                    MessageBox.Show("From Date or To Date Should Not be Empty");
                    return;

                }
                else
                {

                    //progressBar1.Value = 0;
                    //progressBar1.Visible = true;
                    //progressBar1.Maximum = 100000;
                    //progressBar1.Step = 1;
                    //for (int j = 0; j < 100000; j++)
                    //{
                    //    progressBar1.PerformStep();
                    //}

                    DisplayAccounts();

                    progressBar1.Visible = false;
                }

            }
        }

        private void ChkAll_KeyDown(object sender, KeyEventArgs e)
        {
            if (ChkAll.Checked == true)
            {
                txtAccCategory.Clear();
                GrdAccount.Rows.Clear();
            }
        }

        private void txtdtto_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, txtdtto);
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

        private void txtdtfrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, txtdtfrom);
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

        private void txtdtfrom_Leave(object sender, EventArgs e)
        {
            if (txtdtfrom.Text.Length < 10)
            {
                SW.IsDate(txtdtfrom.Text);
                txtdtfrom.Clear();
                txtdtfrom.Focus();
            }
            else if (txtdtfrom.Text != "")
            {
                if (txtdtto.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(txtdtto.Text), Convert.ToDateTime(txtdtfrom.Text), "To Date") == false)
                    {
                        txtdtto.Text = "";
                        txtdtto.Focus();
                    }
                }
            }
        }

        private void txtdtto_Leave(object sender, EventArgs e)
        {
            try
            {
                if (txtdtto.Text.Length < 10)
                {
                    SW.IsDate(txtdtto.Text);
                    txtdtto.Clear();
                    txtdtto.Focus();
                }
                else if (txtdtto.Text != "")
                {
                    if (txtdtfrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtdtfrom.Text), Convert.ToDateTime(txtdtto.Text), "From Date") == false)
                        {
                            txtdtto.Text = "";
                            txtdtto.Focus();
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

        private void DTPTo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtdtto.Text != "")
                {
                    if (txtdtfrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtdtfrom.Text), Convert.ToDateTime(txtdtto.Text), "From Date") == false)
                        {
                            txtdtto.Text = "";
                            txtdtto.Focus();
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

        private void CmbAccCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
             
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            //progressBar1.Value = 0;
            //progressBar1.Visible = true;
            //progressBar1.Maximum = 50000;
            //progressBar1.Step = 1;
            //for (int j = 0; j < 50000; j++)
            //{
            //    progressBar1.PerformStep();
            //}

            DisplayAccounts();

            progressBar1.Visible = false;
        }

        private void ChkAll_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void ChkOpen_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void ChkOpen_MouseClick(object sender, MouseEventArgs e)
        {
           

        }

        



    }
}