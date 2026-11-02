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
    public partial class FrmAccountLedger : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        SqlConnection con;
        SqlCommand cmd;
        double Balance;
        double OpenBalance;
       // SqlDataReader TheReader;    
        public FrmAccountLedger()
        {
            InitializeComponent();
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            string LedgerName = "";
            if ((TxtFromDate.Text == "") && (TxtToDate.Text == ""))
            {
                MessageBox.Show("From Date or To Date Should Not be Empty");

            }
            else
            {
                if (TxtAccountCode.Text != "")
                {


                    if (OptFC.Checked == true)
                    {
                        string bCurrencyCode = SW.SWGet_Name("CurrencyCode", "Tbl_CashBank", "AccCode", TxtAccountCode.Text);
                        if ((bCurrencyCode == "") || (bCurrencyCode == "INR"))
                        {
                            MessageBox.Show("This Account Not a Foreign Currency");
                            return;
                        }
                    }
                    string sql = "";
                    sql = "delete from tbl_AcLedger where UserId ='"+ MdlAuto.StrLoginEmployeeCode +"'";
                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();

                    con = SW.SwotConnection();
                    con.Open();
                    DataSet dsAccount = new DataSet();
                    SqlDataAdapter da = new SqlDataAdapter();
                    sql = "select SchCategory,acchead,FlagCrDr,Fallsunder from Tbl_Account where acccode='" + TxtAccountCode.Text + "' and LocCode='" + TxtLocCode.Text + "' and accyear='" + MdlAuto.StrAccYear + "'";
                    da = new SqlDataAdapter(sql, con);
                    da.Fill(dsAccount, "Tbl_Account");
                    if (dsAccount.Tables[0].Rows.Count > 0)
                    {
                        LedgerName = dsAccount.Tables[0].Rows[0]["Fallsunder"].ToString();
                    }
                    if ((LedgerName == "Fixed Liabilities") || (LedgerName == "Current Liabilities") || (LedgerName == "Direct Incomes") || (LedgerName == "Indirect Incomes") || (LedgerName == "Trading Income") || (LedgerName == "Capital Account") || (LedgerName=="Sales Accounts")||(LedgerName=="Loans (Liability)")||(LedgerName=="Branch/Divisions")||(LedgerName=="Suspense A/C"))
                    {
                        calincome();
                        transfertotable();
                    }
                    else if ((LedgerName == "Fixed Assets") || (LedgerName == "Current Assets") || (LedgerName == "Direct Expenses") || (LedgerName == "Indirect Expenses") || (LedgerName == "Trading Expenses")||(LedgerName=="Investments")||(LedgerName=="Purchase Accounts")||(LedgerName=="Misc.Expenses(ASSET)"))
                    {
                        calcashbank();
                        transfertotable();
                    }
                    con.Close();
       
                    //String strFormula = "";
                    //FrmRptView FrmRptView = new FrmRptView("Reports//Ledger.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "Ledger");
                    //FrmRptView.Show();
                    
                    String strFormula = "";
                    strFormula = ("({Tbl_AcLedger.UserID} = '") + MdlAuto.StrLoginEmployeeCode + "')";
                    if (ChkMonthly.Checked == true)
                    {
                        FrmRptView FrmRptView1 = new FrmRptView("Reports//Ledgermonth.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "Ledger");
                        FrmRptView1.Show();
                    }
                    else
                    {
                        FrmRptView FrmRptView = new FrmRptView("Reports//Ledger.rpt", strFormula, "Bt", Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtToDate.Text).ToString("dd/MM/yyyy"), 1, "Ledger");
                        FrmRptView.Show();
                    }
                }
            }
        }

        public void calcashbank()
        {
            double opbal; double DbAmount; double CrAmount; double OpenDbAmount; double OpenCrAmount;
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0; OpenBalance = 0; OpenDbAmount = 0; OpenCrAmount = 0;

            opbal = Convert.ToDouble(SW.SWGet_SumQtyThree("OpenBal", "Tbl_Account", "AccCode", TxtAccountCode.Text, "LocCode", TxtLocCode.Text, "AccYear", MdlAuto.StrAccYear));


            string strsql = "";
            string FLAGCRDR = "";
            string FlagOpenCrDr = "";

            FLAGCRDR = SW.SWGet_NameThree("FlagCrDr", "Tbl_Account", "AccCode", TxtAccountCode.Text, "LocCode", TxtLocCode.Text, "AccYear", MdlAuto.StrAccYear);
            FlagOpenCrDr = SW.SWGet_NameThree("OpenCrDr", "Tbl_Account", "AccCode", TxtAccountCode.Text, "LocCode", TxtLocCode.Text, "AccYear", MdlAuto.StrAccYear);

            DataSet dsOpen = new DataSet();
            SqlDataAdapter daopen = new SqlDataAdapter();
            if (OptFC.Checked == true)
            {
                strsql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where DbEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            }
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
            if (OptFC.Checked == true)
            {
                strsql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where CrEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            }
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


            if (FLAGCRDR != FlagOpenCrDr.ToString().Substring(0, 1))
            {
                OpenBalance = opbal - OpenDbAmount - OpenCrAmount;
            }
            else
            {
                OpenBalance = (opbal + OpenDbAmount) - OpenCrAmount;
            }
            //if (opbal <0)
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
            if (OptFC.Checked == true)
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where DbEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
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

            //DbAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "DbEntry", TxtAccountCode.Text, "AccYear", MdlAuto.StrAccYear));
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            if (OptFC.Checked == true)
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where CrEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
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
            //CrAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "CrEntry", TxtAccountCode.Text, "AccYear", MdlAuto.StrAccYear));

            //if (OpenBalance < 0)
            //{
            //    Balance = OpenBalance - DbAmount - CrAmount;
            //}
            //else
            //{
                Balance = (OpenBalance + DbAmount) - CrAmount;
              //  Total = temp + temp1 - temp2;
           // }

          //  Balance = ((opbal) + (DbAmount)) - (CrAmount);


        }
        public void calincome()
        {
            double opbal; double DbAmount; double CrAmount; double OpenDbAmount; double OpenCrAmount;

            string strsql = "";
            string FLAGCRDR = "";
            string FlagOpenCrDr = "";
            opbal = 0; DbAmount = 0; CrAmount = 0; Balance = 0; OpenBalance = 0; OpenDbAmount = 0; OpenCrAmount = 0;

            opbal = Convert.ToDouble(SW.SWGet_SumQtyThree("OpenBal", "Tbl_Account", "AccCode", TxtAccountCode.Text, "LocCode", TxtLocCode.Text, "AccYear", MdlAuto.StrAccYear));

            FLAGCRDR = SW.SWGet_NameTwo("FlagCrDr", "Tbl_Account", "AccCode", TxtAccountCode.Text, "LocCode", TxtLocCode.Text);

            FlagOpenCrDr = SW.SWGet_NameTwo("OpenCrDr", "Tbl_Account", "AccCode", TxtAccountCode.Text, "LocCode", TxtLocCode.Text);

          

            DataSet dsOpen = new DataSet();
            SqlDataAdapter daopen = new SqlDataAdapter();
            if (OptFC.Checked == true)
            {
                strsql = "Select sum(OtherAmount) as amt from Tbl_GAcTransaction where DbEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            }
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
            if (OptFC.Checked == true)
            {
                strsql = "Select sum(OtherAmount) as amt from Tbl_GAcTransaction where CrEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                strsql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate < '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "'";
            }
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

           // FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", TxtAccountCode.Text);
            if (FLAGCRDR != FlagOpenCrDr.ToString().Substring(0, 1))
            {
                OpenBalance = (opbal + OpenDbAmount) - OpenCrAmount;
            }
            else
            {
                OpenBalance = opbal - OpenDbAmount + OpenCrAmount;
            }
            //if (opbal <0)
            //{
            //    OpenBalance = opbal - OpenDbAmount + OpenCrAmount;
            //   // OpenBalance - DbAmount + CrAmount;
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
            if (OptFC.Checked == true)
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where DbEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where DbEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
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
            //DbAmount =  Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "DbEntry",TxtAccountCode.Text, "AccYear",  MdlAuto.StrAccYear));
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            if (OptFC.Checked == true)
            {
                sql = "Select sum(otheramount) as amt from Tbl_GAcTransaction where CrEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "Select sum(amount) as amt from Tbl_GAcTransaction where CrEntry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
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
            //CrAmount = Convert.ToDouble(SW.SWGet_SumQtyTwo("Amount", "Tbl_GAcTransaction", "CrEntry", TxtAccountCode.Text, "AccYear", MdlAuto.StrAccYear));


            //if (OpenBalance < 0)
            //{
            //    Balance = OpenBalance - DbAmount - CrAmount;
            //}
            //else
            //{
                Balance = OpenBalance - DbAmount + CrAmount;
            //}

              //  Total = temp - temp1 + temp2;
            //Balance = opbal - DbAmount + CrAmount;

        }
        public void transfertotable()
        {
            string AccType="";
            string sql="";
            string FLAGCRDR = "";
            string FlagOpenCrDr = "";
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            sql = "Select openbal,opendate,schcategory,accname,FallsUnder from Tbl_Account where AccCode='" + TxtAccountCode.Text + "' and LocCode='" + TxtLocCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "'";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            if (dsnew.Tables[0].Rows.Count > 0)
            {
                FLAGCRDR = SW.SWGet_NameThree("FlagCrDr", "Tbl_Account", "AccCode", TxtAccountCode.Text, "LocCode", TxtLocCode.Text, "AccYear", MdlAuto.StrAccYear);
                FlagOpenCrDr = SW.SWGet_NameThree("OpenCrDr", "Tbl_Account", "AccCode", TxtAccountCode.Text, "LocCode", TxtLocCode.Text, "AccYear", MdlAuto.StrAccYear);

                //if ((LedgerName == "Fixed Liabilities") || (LedgerName == "Current Liabilities") || (LedgerName == "Direct Incomes") || (LedgerName == "Indirect Incomes") || (LedgerName == "Trading Income") || (LedgerName == "Capital Account") || (LedgerName=="Sales Accounts")||(LedgerName=="Loans (Liability)")||(LedgerName=="Branch/Divisions")||(LedgerName=="Suspense A/C"))
                //    {
                //        calincome();
                //        transfertotable();
                //    }
                //    else if ((LedgerName == "Fixed Assets") || (LedgerName == "Current Assets") || (LedgerName == "Direct Expenses") || (LedgerName == "Indirect Expenses") || (LedgerName == "Trading Expenses")||(LedgerName=="Investments")||(LedgerName=="Purchase Accounts")||(LedgerName=="Misc.Expenses(ASSET)"))
                //    {

                if ((dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()=="Current Liabilities")||(dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()== "Fixed Liabilities") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()== "Direct Incomes")|| (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()== "Indirect Incomes") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Trading Income")||(dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Capital Account")||(dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()=="Sales Accounts")||(dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()=="Loans (Liability)")||(dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()=="Branch/Divisions")||(dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()=="Suspense A/C"))
                {
                    AccType = TxtAccountCode.Text+" - "+ dsnew.Tables[0].Rows[0]["accname"].ToString();
                    //sql = "insert into tbl_AcLedger(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(dsnew.Tables[0].Rows[0]["opendate"].ToString()).ToString("MM/dd/yyyy") + "','" + AccType + "','C',2,'Opening Balance','" + TxtAccountCode.Text + "S" + "',0)";

                    if (FLAGCRDR != FlagOpenCrDr.ToString().Substring(0, 1))
                    {
                        sql = "insert into tbl_AcLedger(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno,LedgSlNo,UserId)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "','" + AccType + "','D',2,'Opening Balance','" + TxtAccountCode.Text + "S" + "',0,'" + TxtAccountCode.Text + "','" + MdlAuto.StrLoginEmployeeCode + "')";
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                    }
                    else
                    {
                        sql = "insert into tbl_AcLedger(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno,LedgSlNo,UserId)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "','" + AccType + "','C',2,'Opening Balance','" + TxtAccountCode.Text + "S" + "',0,'" + TxtAccountCode.Text + "','" + MdlAuto.StrLoginEmployeeCode + "')";
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                    }
                }
                else if ((dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()== "Current Assets") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()== "Fixed Assets") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()== "Direct Expenses") || (dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()== "Indirect Expenses")||(dsnew.Tables[0].Rows[0]["FallsUnder"].ToString() == "Trading Expenses")||(dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()=="Investments")||(dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()=="Purchase Accounts")||(dsnew.Tables[0].Rows[0]["FallsUnder"].ToString()=="Misc.Expenses(ASSET)"))
                {
                    AccType = TxtAccountCode.Text + " - " + dsnew.Tables[0].Rows[0]["accname"].ToString();
                    //sql = "insert into tbl_AcLedger(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(dsnew.Tables[0].Rows[0]["opendate"].ToString()).ToString("MM/dd/yyyy") + "','" + AccType + "','D',2,'Opening Balance','" + TxtAccountCode.Text + "S" + "',0)";
                    if (FLAGCRDR != FlagOpenCrDr.ToString().Substring(0, 1))
                    {
                        sql = "insert into tbl_AcLedger(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno,LedgSlNo,UserId)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "','" + AccType + "','C',2,'Opening Balance','" + TxtAccountCode.Text + "S" + "',0,'" + TxtAccountCode.Text + "','" + MdlAuto.StrLoginEmployeeCode + "')";
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                    }
                    else
                    {
                        sql = "insert into tbl_AcLedger(acccode,particulars, amount,  dat, acctype, flagdc,stat,accname,saleshd,ledno,LedgSlNo,UserId)  values ('Opening Balance','Opening Balance'," + OpenBalance + ",'" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "','" + AccType + "','D',2,'Opening Balance','" + TxtAccountCode.Text + "S" + "',0,'" + TxtAccountCode.Text + "','" + MdlAuto.StrLoginEmployeeCode + "')";
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                    }
                }

            }
            int intcnt = 0;
            DataSet ds1 = new DataSet();
            SqlDataAdapter da2 = new SqlDataAdapter();
            if (OptFC.Checked == true)
            {
                sql = "select dbentry,otherAmount,VoucherDate,narration,VoucherNo,(case when ChequeNo=null then'' else ChequeNo end)ChequeNo,FlagG,voucherdateT,datepos,saleshd from Tbl_GAcTransaction where otherAmount>0 and  crentry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "select dbentry,Amount,VoucherDate,narration,VoucherNo,(case when ChequeNo=null then'' else ChequeNo end)ChequeNo,FlagG,voucherdateT,datepos,saleshd from Tbl_GAcTransaction where crentry='" + TxtAccountCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "' and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            da2 = new SqlDataAdapter(sql,con);
            da2.Fill(ds1, "Tbl_Account");
            intcnt = ds1.Tables[0].Rows.Count;
            string strAccname = "";
            for (int intinc = 0; intinc < intcnt; intinc++)
            {
                strAccname = SW.SWGet_NameTwo("AccName", "Tbl_Account", "accCode", ds1.Tables[0].Rows[intinc].ItemArray[9].ToString(),"LocCode",TxtLocCode.Text);
                string strflagg="";
                if (ds1.Tables[0].Rows[intinc].ItemArray[5].Equals(DBNull.Value))
                {
                    strflagg="";
                }
                else
                {
                    strflagg=ds1.Tables[0].Rows[intinc].ItemArray[5].ToString();
                }
                sql = "insert into tbl_AcLedger (acccode,particulars, amount,  dat, acctype, flagdc,narration,VOucherNo,FlagG,saleshd,accname,ledno,LedgSlNo,UserId) values ('" + ds1.Tables[0].Rows[intinc].ItemArray[0] + "','" + strAccname + "'," + Math.Abs(Convert.ToDouble(ds1.Tables[0].Rows[intinc].ItemArray[1])) + ",'" + Convert.ToDateTime(ds1.Tables[0].Rows[intinc].ItemArray[2]).ToString("MM/dd/yyyy") + "','" + (AccType.ToString().ToUpper()) + "','C','" + ds1.Tables[0].Rows[intinc].ItemArray[3] + "','" + ds1.Tables[0].Rows[intinc].ItemArray[4] + "','" + strflagg + "','" + ds1.Tables[0].Rows[intinc].ItemArray[9] + "','" + strAccname + "','" + TxtAccountCode.Text + "S" + "','" + TxtAccountCode.Text + "','" + MdlAuto.StrLoginEmployeeCode + "')";
                 cmd = new SqlCommand(sql, con);
                 cmd.ExecuteNonQuery();
            }
            ds1 = new DataSet();
            if (OptFC.Checked == true)
            {
                sql = "select crentry,otherAmount,VoucherDate,narration,VoucherNo,(case when ChequeNo=null then'' else ChequeNo end)ChequeNo,FlagG,voucherdateT,datepos,saleshd from Tbl_GAcTransaction where otherAmount>0 and dbentry='" + (TxtAccountCode.Text) + "' And AccYear='" + MdlAuto.StrAccYear + "'and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            else
            {
                sql = "select crentry,Amount,VoucherDate,narration,VoucherNo,(case when ChequeNo=null then'' else ChequeNo end)ChequeNo,FlagG,voucherdateT,datepos,saleshd from Tbl_GAcTransaction where dbentry='" + (TxtAccountCode.Text) + "' And AccYear='" + MdlAuto.StrAccYear + "'and voucherdate between '" + Convert.ToDateTime(TxtFromDate.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "'";
            }
            da1 = new SqlDataAdapter(sql,con);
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
                strAccname = SW.SWGet_NameTwo("AccName", "Tbl_Account", "accCode", ds1.Tables[0].Rows[intinc].ItemArray[9].ToString(),"LocCode",TxtLocCode.Text);
                sql = "insert into tbl_AcLedger (acccode,particulars, amount,  dat, acctype, flagdc,narration,VOucherNo,FlagG,saleshd,accname,ledno,LedgSlNo,UserId ) values ('" + ds1.Tables[0].Rows[intinc].ItemArray[9] + "','" + strAccname + "'," + Math.Abs(Convert.ToDouble(ds1.Tables[0].Rows[intinc].ItemArray[1].ToString())) + ",'" + Convert.ToDateTime(ds1.Tables[0].Rows[intinc].ItemArray[2]).ToString("MM/dd/yyyy") + "','" + AccType.ToString().ToUpper() + "','D','" + ds1.Tables[0].Rows[intinc].ItemArray[3] + "','" + ds1.Tables[0].Rows[intinc].ItemArray[4] + "','" + strflagg + "','" + ds1.Tables[0].Rows[intinc].ItemArray[9] + "','" + strAccname + "','" + TxtAccountCode.Text + "S" + "','" + TxtAccountCode.Text + "','" + MdlAuto.StrLoginEmployeeCode + "')";
                cmd = new SqlCommand(sql, con);
                cmd.ExecuteNonQuery();
            }
            clbal();
        }
        public void clbal()
        {
            string ledgername;
            string sql;
            DataSet ds = new DataSet();
            SqlDataAdapter da = new SqlDataAdapter();
            sql = "select schcategory,AccName,FallsUnder from Tbl_Account where AccCode='" + TxtAccountCode.Text + "' and LocCode='" + TxtLocCode.Text + "' And AccYear='" + MdlAuto.StrAccYear + "'";
            da = new SqlDataAdapter(sql, con);
            da.Fill(ds, "Tbl_Account");
            if (ds.Tables[0].Rows.Count > 0)
            {
                ledgername = ds.Tables[0].Rows[0].ItemArray[2].ToString();
                if ((ledgername == "Fixed Liabilities") || (ledgername == "Current Liabilities") || (ledgername == "Direct Incomes") || (ledgername == "Indirect Incomes") || (ledgername == "Trading Income") || (ledgername == "Capital Account") || (ledgername == "Sales Accounts") || (ledgername == "Loans (Liability)") || (ledgername == "Branch/Divisions") || (ledgername == "Suspense A/C"))
                {
                    sql = "insert into tbl_AcLedger (acccode,particulars, amount,  dat, acctype, flagdc,datT,accname,saleshd,ledno,LedgSlNo,UserId ) values ('Closing Balance','Closing Balance'," + Balance + ",'" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "','" + TxtAccountCode.Text + " - " + ds.Tables[0].Rows[0].ItemArray[1].ToString() + "','D','" + Convert.ToDateTime(DateTime.Now.ToString()).ToString("MM/dd/yyyy") + "','" + TxtAccountCode.Text + "','" + TxtAccountCode.Text + "S" + "','Z30000','" + TxtAccountCode.Text + "','" + MdlAuto.StrLoginEmployeeCode + "')";
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                }
                else if ((ledgername == "Fixed Assets") || (ledgername == "Current Assets") || (ledgername == "Direct Expenses") || (ledgername == "Indirect Expenses") || (ledgername == "Trading Expenses") || (ledgername == "Investments") || (ledgername == "Purchase Accounts") || (ledgername == "Misc.Expenses(ASSET)"))
                {
                    sql = "insert into tbl_AcLedger (acccode,particulars, amount,  dat, acctype, flagdc,datT ,accname,saleshd,ledno,LedgSlNo,UserId) values ('Closing Balance','Closing Balance'," + Balance + ",'" + Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy") + "','" + TxtAccountCode.Text + " - " + ds.Tables[0].Rows[0].ItemArray[1].ToString() + "','C','" + Convert.ToDateTime(DateTime.Now).ToString("MM/dd/yyyy") + "','" + TxtAccountCode.Text + "','" + TxtAccountCode.Text + "S" + "','Z30000','" + TxtAccountCode.Text + "','" + MdlAuto.StrLoginEmployeeCode + "')";
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                }
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AccountCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountLedger");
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
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "AccountCode":
                    MdlAuto.ReplaceSearch = 1;
                    SW.SWComSearch("select distinct AccCode,AccName from Tbl_Account where LocCode='" + TxtLocCode.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' ", "AccountCode", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "LocationCode":
                    MdlAuto.ReplaceSearch = 1;
                    SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location ", "LocationCode", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
               

            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "AccountCode":
                    TxtAccountCode.Text = FrmView.listvar;
                    TxtAccountName.Text = FrmView.ListSubVar;
                    break;


                case "LocationCode":
                    TxtLocCode.Text = FrmView.listvar;
                    TxtLocName.Text = FrmView.ListSubVar;
                    break;
               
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
                        Callsearch("AccountCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountLedger");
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
                    Callsearch("AccountCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountLedger");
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

        private void FrmAccountLedger_FormClosing(object sender, FormClosingEventArgs e)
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
            this.Hide();
        }

        private void FrmAccountLedger_Load(object sender, EventArgs e)
        {
            TxtFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0,4));
            TxtToDate.Text = Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtToDate.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void FrmAccountLedger_KeyPress(object sender, KeyPressEventArgs e)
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtLocName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LocationCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountLedger");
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

        private void TxtLocName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LocationCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountLedger");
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

        private void TxtLocName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AccountLedger");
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
    }
}
