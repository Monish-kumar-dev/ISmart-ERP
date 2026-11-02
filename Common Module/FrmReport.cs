using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Microsoft.VisualBasic;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmReport : Form
    {
        string StrRptDest;
        int strOptBase;
        int MonthNo = 0;

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        SqlConnection con;
        SqlCommand cmd;
        Double temp, temp1, temp2;
        Double Ctemp, Ctemp1, Ctemp2, CTotal;
        Double Total;
        String AccCode, AccName, AccYr, SchCategory, accmode, OpenAccMode;

        public FrmReport()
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
      
        public void ShowRec()
        {
            try
            {
                if (Convert.ToInt16(strOptBase) == 0)
                {
                    txtOption.Text = FrmView.listvar;
                    //txtBased.Text = "";
                    //TxtBase2.Text = "";
                    txtBased.Focus();
                }
                else if (Convert.ToInt16(strOptBase) == 1)
                {
                    txtBased.Text = FrmView.listvar;
                    //TxtBase2.Text = "";
                    TxtBase2.Focus();
                }
                else if (Convert.ToInt16(strOptBase) == 2)
                {
                    if (MdlAuto.StrReportVar == "SupplierPOAmendment")
                    {
                        TxtBase2.Text = FrmView.ListSubVar1;
                        BtnPreview.Focus();
                    }
                    else
                    {
                        TxtBase2.Text = FrmView.listvar;
                        BtnPreview.Focus();
                    }
                }
                else if (Convert.ToInt16(strOptBase) == 3)
                {
                    TxtWeekNo.Text = FrmView.listvar;
                    TxtYear.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("yyyy");
                    txtOption.Focus();
                    return;
                }
                BtnPreview.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void OptBetweenDates_CheckedChanged(System.Object sender, System.EventArgs e)
        {
            try
            {
                if (OptBetweenDates.Checked == true)
                {
                    DTPFrom.Text = "";
                    DTPTo.Text = "";
                    txtOption.Text = "";
                    txtBased.Text = "";
                    txtOption.Visible = true;
                    txtBased.Visible = true;
                    lblOption.Visible = true;
                    lblBase.Visible = true;
                    lblOptionF1.Visible = true;
                    txtdtfrom.Visible = true;
                    txtdtto.Visible = true;
                    LblFrom.Visible = true;
                    LblTo.Visible = true;
                    DTPFrom.Visible = true;
                    DTPTo.Visible = true;
                    if (MdlAuto.StrReportVar == "Rptsalesregister")
                    {
                        if (txtOption.Text == "" && txtBased.Text != "")
                        {
                            MdlAuto.StrRptName = "Reports\\InvoiceSummaryProj.rpt";
                        }
                        else
                        {
                            MdlAuto.StrRptName = "Reports\\SalesRegister.rpt";
                        }
                    }
                    if (MdlAuto.StrReportVar == "RptProfitLoss")
                    {
                        OptBetweenDates.Checked = true;
                        OptAll.Visible = false;
                        OptParticular.Visible = false;
                        Grp.Visible = true;
                        lblOption.Visible = false;
                        txtOption.Visible = false;
                        lblOptionF1.Visible = false;
                        OptLedger.Checked = true;
                    }
                    else if (MdlAuto.StrReportVar == "RptBalanceSheet")
                    {
                        OptBetweenDates.Checked = true;
                        OptAll.Visible = false;
                        OptParticular.Visible = false;
                        Grp.Visible = true;
                        lblOption.Visible = false;
                        txtOption.Visible = false;
                        lblOptionF1.Visible = false;
                        OptLedger.Checked = true;
                    }
                    if (MdlAuto.StrReportVar == "RptTax")
                    {
                        txtOption.Visible = true;
                        lblOption.Visible = true;
                    }
                    if (MdlAuto.StrReportVar == "RptDebit" || MdlAuto.StrReportVar == "RptCredit" || MdlAuto.StrReportVar == "RptCustRecpt" || MdlAuto.StrReportVar == "RptJournal" || MdlAuto.StrReportVar == "RptSystemJV")
                    {
                        txtOption.Visible = false;
                        lblOption.Visible = false;
                    }

                    if (MdlAuto.StrReportVar == "RptBankRecpt" || MdlAuto.StrReportVar == "RptCashRecept" || MdlAuto.StrReportVar == "RptContra")
                    {
                        txtOption.Visible = false;
                        lblOption.Visible = false;
                    }
                    if (MdlAuto.StrReportVar == "RptBankPay" || MdlAuto.StrReportVar == "RptCashPay")
                    {
                        lblOption.Text = "Account Code";
                    }
                    if (MdlAuto.intOptBet == 1)
                    {
                        OptBetweenDates.Visible = true;
                    }
                    if (MdlAuto.intOptBas == 1)
                    {
                        lblBase.Visible = true;
                        txtBased.Visible = true;
                    }
                    else
                    {
                        lblBase.Visible = false;
                        txtBased.Visible = false;
                    }
                    if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                    {
                        ChkCumulative.Visible = true;
                    }
                    else
                    {
                        ChkCumulative.Checked = false;
                        ChkCumulative.Visible = false;
                    }
                    if ((MdlAuto.StrReportVar == "RptTrailBals") || (MdlAuto.StrReportVar == "RptTrailBals1") || (MdlAuto.StrReportVar == "RptTrailBalsOpen"))
                    {
                        OptBetweenDates.Checked = true;
                        OptAll.Visible = false;
                        OptParticular.Visible = false;
                        Grp.Visible = true;
                        lblOption.Visible = false;
                        txtOption.Visible = false;
                        lblOptionF1.Visible = false;
                        txtdtfrom.Text = "01/04/2013";
                        if (MdlAuto.StrReportVar == "RptTrailBalsOpen")
                        {
                            txtdtfrom.Text = "01/04/2013";
                            txtdtto.Text = "01/04/2013";
                            LblFrom.Visible = false;
                            LblTo.Visible = false;
                            txtdtfrom.Visible = false;
                            txtdtto.Visible = false;
                            DTPFrom.Visible = false;
                            DTPTo.Visible = false;
                        }
                    }
                    if (MdlAuto.StrReportVar == "RptCustRecpt")
                    {
                        ChkCumulative.Visible = true;
                        txtOption.Visible = true;
                        lblOption.Visible = true;
                        lblOption.Text = "Project Code";
                    }
                    if (MdlAuto.StrReportVar == "SupplierPO" || MdlAuto.StrReportVar == "SupplierPOAmendment" || MdlAuto.StrReportVar == "SupplierSch" || MdlAuto.StrReportVar == "SubConSch" || MdlAuto.StrReportVar == "SubConSchAmd")
                    {
                        LblBase2.Text = MdlAuto.strBaseNamedescription;
                        TxtBase2.Visible = true;
                        LblBase2.Visible = true;
                    }
                   
                    txtdtfrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    DTPFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    txtdtto.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    DTPTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

                    if (SW.SWValidateDate(Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        txtdtto.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        DTPTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                }
                else
                {
                    OptBetweenDates.Visible = false;
                    txtOption.Visible = false;
                    txtBased.Visible = false;
                    lblOption.Visible = false;
                    lblBase.Visible = false;
                    lblOptionF1.Visible = false;
                    txtdtfrom.Visible = false;
                    txtdtto.Visible = false;
                    LblFrom.Visible = false;
                    LblTo.Visible = false;
                    DTPFrom.Visible = false;
                    DTPTo.Visible = false;
                    ChkCumulative.Visible = false;
                    ChkCumulative.Checked = false;
                    if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                    {
                        ChkCumulative.Visible = false;
                        ChkCumulative.Checked = false;
                    }
                }
                if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                {
                    txtBased.Visible = true;
                    lblBase.Text = "Customer Code";
                    lblBase.Visible = true;
                    TxtBase2.Visible = true;
                    LblBase2.Text = "Project Code";
                    LblBase2.Visible = true;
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

        private void DTPTo_ValueChanged(System.Object sender, System.EventArgs e)
        {
            try
            {
                txtdtto.Text = DTPTo.Text;
                if (MdlAuto.StrReportVar != "AttendanceDetailsEmp")
                {
                    txtOption.Text = "";
                    txtBased.Text = "";
                    TxtBase2.Text = "";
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

        private void DTPFrom_ValueChanged(System.Object sender, System.EventArgs e)
        {
            try
            {
                txtdtfrom.Text = DTPFrom.Text;
                if (MdlAuto.StrReportVar != "AttendanceDetailsEmp")
                {
                    txtOption.Text = "";
                    txtBased.Text = "";
                    TxtBase2.Text = "";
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
        private void BOMAll()
        {
            //SqlConnection con;
            //con = SW.SwotConnection();
            //con.Open();
            //String Sql;4
            //Sql = "Truncate Table  Tbl_BomAllMaterial";
            //SqlCommand Cmd = new SqlCommand(Sql, con);
            //Cmd.ExecuteNonQuery();
            //con.Close();

            string strFormula;
            if (OptAll.Checked)
            {
                con = SW.SwotConnection();
                SqlDataAdapter SDA = new SqlDataAdapter();
                DataSet DS = new DataSet();
                SDA = new SqlDataAdapter("Select Itemcode from Tbl_BOMHd ", con);
                SDA.Fill(DS, "Table1");
                int row = DS.Tables[0].Rows.Count;
                if (DS.Tables["Table1"].Rows.Count > 0)
                {
                    int i = 0;
                    while (i < row)
                    {

                        //BL.BOMAll(Convert.ToString(DS.Tables[0].Rows[i].ItemArray[0].ToString()), Convert.ToString(DS.Tables[0].Rows[i].ItemArray[0].ToString()), 1);
                        BL.BOMAll(Convert.ToString(DS.Tables["Table1"].Rows[i]["Itemcode"]));
                        i++;

                    }

                }
                FrmRptView frmrep = new FrmRptView("Reports\\BomAll.rpt", "", "all", "", "", 0, "");
                frmrep.Show();
            }
            else if (OptParticular.Checked)
            {
                BL.BOMAll(txtOption.Text);
                strFormula = ("({Tbl_BOMHd.ItemCode} = '") + txtOption.Text + "')";
                FrmRptView frmrep = new FrmRptView("Reports\\Bom.rpt", strFormula, "Bt", "", "", 0, "");
                frmrep.Show();
            }
        }
        private void RepCall()        
         {
             try
             {
                 string strFormula = "";
                 if (MdlAuto.StrReportVar == "RptDeletedVoucher")
                 {
                        if (ChkDeletedVoucher.Checked == true)
                        {
                            MdlAuto.StrRptName = "Reports//DeletedVouchers.rpt";
                            MdlAuto.StrRptName1 = "Reports//DeletedVouchers.rpt";
                            MdlAuto.StrTbName = "ViwDeletedVoucher";
                        }
                        else if (ChkCanceledVoucher.Checked == true)
                        {
                            MdlAuto.StrRptName = "Reports//CanceledVoucher.rpt";
                            MdlAuto.StrRptName1 = "Reports//CanceledVoucher.rpt";
                            MdlAuto.StrTbName = "ViwCanceledVoucher";
                        } 
                        else if (ChkEditedVoucher.Checked == true)
                        {
                            MdlAuto.StrRptName = "Reports//EditedVoucher.rpt";
                            MdlAuto.StrRptName1 = "Reports//EditedVoucher.rpt";
                            MdlAuto.StrTbName = "ViwEditedVoucher";
                        }
                 }
                 if (MdlAuto.StrReportVar == "AttendanceDetails" || MdlAuto.StrReportVar == "AttendanceDetailsEmp")
                 {
                     con = SW.SwotConnection();
                     con.Open();
                     string qry1 = "USPI_ADDLeaveDaysDates '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MMM/yyyy") + "','" + Convert.ToDateTime(txtdtto.Text).ToString("dd/MMM/yyyy") + "'";
                     SqlCommand cmd = new SqlCommand(qry1, con);
                     cmd.ExecuteNonQuery();
                     con.Close();
                 }
                 if (MdlAuto.StrReportVar == "RptEmployeeWorkedDetMonthly")
                 {
                     int Count = SW.ChkRecordsTwo(MdlAuto.StrTbName, "WorkedMonth", CmbMonth.Text, "WorkedYear", TxtYear.Text);
                     if (Count > 0)
                     {
                         strFormula = ("({ViwEmployeeWorkedDet.WorkedMonth} = '") + CmbMonth.Text + "')";
                         strFormula = strFormula + " and ({ViwEmployeeWorkedDet.WorkedYear}=" + TxtYear.Text + ")";
                         FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                         frmreport1.Show();
                         return;
                     }
                     else
                     {
                         MessageBox.Show("No records found", CompanyName);
                         return;
                     }
                 }

                 if (MdlAuto.StrReportVar == "RptEsic")
                 {
                     if (txtOption.Text != "" && txtBased.Text != "")
                     {
                         con = SW.SwotConnection();
                         con.Open();
                         string qry1 = "Delete from Tbl_WorkDaysRpt";
                         SqlCommand cmd = new SqlCommand(qry1, con);
                         cmd.ExecuteNonQuery();
                         con.Close();

                         DataTable dt = new DataTable();
                         String month = Convert.ToString(CmbMonth.SelectedIndex + 1);
                         dt = BL.SelectEsi(txtOption.Text, month, TxtYear.Text, "Esic");

                         strFormula = ("({viwEsiReport.PMonth} = '") + CmbMonth.Text + "')";
                         strFormula = strFormula + " and ({viwEsiReport.PYear}=" + TxtYear.Text + ")";
                         strFormula = strFormula + " and ({viwEsiReport.DepartmentCode}='" + txtOption.Text + "')";
                         //if (txtBased.Text != "")
                         //{
                             strFormula = strFormula + " and ({viwEsiReport.EmployeeCode}='" + txtBased.Text + "')";
                         //}
                         FrmRptView FrmRptView = new FrmRptView("Reports//Esic.rpt", strFormula, "Bt", "", "", 0, "Esic");
                         FrmRptView.Show();
                         return;
                     }
                     else if (txtOption.Text != "" && txtBased.Text =="")
                     {
                         con = SW.SwotConnection();
                         con.Open();
                         string qry1 = "Delete from Tbl_WorkDaysRpt";
                         SqlCommand cmd = new SqlCommand(qry1, con);
                         cmd.ExecuteNonQuery();
                         con.Close();

                         DataTable dt = new DataTable();
                         String month = Convert.ToString(CmbMonth.SelectedIndex + 1);
                         dt = BL.SelectEsi(txtOption.Text, month, TxtYear.Text, "Esic");

                         strFormula = ("({viwEsiReport.PMonth} = '") + CmbMonth.Text + "')";
                         strFormula = strFormula + " and ({viwEsiReport.PYear}=" + TxtYear.Text + ")";
                         strFormula = strFormula + " and ({viwEsiReport.DepartmentCode}='" + txtOption.Text + "')";
                         FrmRptView FrmRptView = new FrmRptView("Reports//Esic.rpt", strFormula, "Bt", "", "", 0, "Esic");
                         FrmRptView.Show();
                         return;
                     }
                     else if((txtOption.Text == "" && txtBased.Text =="") || txtBased.Text !="" && txtOption.Text =="" )
                     {
                         con = SW.SwotConnection();
                         con.Open();
                         string qry1 = "Delete from Tbl_WorkDaysRpt";
                         SqlCommand cmd = new SqlCommand(qry1, con);
                         cmd.ExecuteNonQuery();
                         con.Close();

                         DataTable dtemp = new DataTable();
                         dtemp = BL.SelectEmployeeMaster("", "", "Fill");
                         if (dtemp.Rows.Count > 0)
                         {
                             for (int i = 0; i < dtemp.Rows.Count; i++)
                             {
                                 string Empcode = dtemp.Rows[i]["EmployeeCode"].ToString();
                                 DataTable dt = new DataTable();
                                 String month = Convert.ToString(CmbMonth.SelectedIndex + 1);
                                 dt = BL.SelectEsi(Empcode, month, TxtYear.Text, "Esic");
                             }
                         }
                         strFormula = ("({viwEsiReport.PMonth} = '") + CmbMonth.Text + "')";
                         strFormula = strFormula + " and ({viwEsiReport.PYear}=" + TxtYear.Text + ")";
                         if (txtBased.Text != "")
                         {
                             strFormula = strFormula + " and ({viwEsiReport.EmployeeCode}='" + txtBased.Text + "')";
                         }
                         FrmRptView FrmRptView = new FrmRptView("Reports//Esic.rpt", strFormula, "Bt", "", "", 0, "Esic");
                         FrmRptView.Show();
                         return;
                     }
                 }

///

                 else if (MdlAuto.StrReportVar == "RptCSV")
                 {
                     if (CmbRptType.Text == "PF")
                     {
                         int Count = SW.ChkRecordsTwo(MdlAuto.StrTbName, "PMonth", CmbMonth.Text, "PYear", TxtYear.Text);
                         if (Count > 0)
                         {
                             if (txtOption.Text != "")
                             {
                                 strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                                 strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                                 strFormula = strFormula + " and ({Tbl_SalaryProcess.DepartmentCode}='" + txtOption.Text + "')";
                                 FrmRptView FrmRptView = new FrmRptView("Reports//PFDetails.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                 FrmRptView.Show();
                                 return;
                             }
                             else
                             {
                                 strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                                 strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                                 FrmRptView FrmRptView = new FrmRptView("Reports//PFDetails.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                 FrmRptView.Show();
                                 return;
                             }
                         }
                         else
                         {
                             MessageBox.Show("No records found", CompanyName);
                             return;
                         }
                     }
                     else
                     {
                         con = SW.SwotConnection();
                         con.Open();
                         string qry1 = "Delete from Tbl_Dates";
                         SqlCommand cmd = new SqlCommand(qry1, con);
                         cmd.ExecuteNonQuery();
                         con.Close();

                         DataTable dtemp = new DataTable();
                         dtemp = BL.SelectEmployeeMaster("", "", "Fill");
                         if (dtemp.Rows.Count > 0)
                         {
                             for (int i = 0; i < dtemp.Rows.Count; i++)
                             {
                                 string Empcode = dtemp.Rows[i]["EmployeeCode"].ToString();
                                 DataTable dt = new DataTable();
                                 String month = Convert.ToString(CmbMonth.SelectedIndex + 1);
                                 dt = BL.SelectEsi(Empcode, month, TxtYear.Text, "PfWorking");
                             }
                         }
                         int Count = SW.ChkRecordsTwo(MdlAuto.StrTbName, "PMonth", CmbMonth.Text, "PYear", TxtYear.Text);
                         if (Count > 0)
                         {
                             if (txtOption.Text != "")
                             {
                                 strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                                 strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                                 strFormula = strFormula + " and ({Tbl_SalaryProcess.DepartmentCode}='" + txtOption.Text + "')";
                                 FrmRptView FrmRptView = new FrmRptView("Reports//PFWorking.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                 FrmRptView.Show();
                                 return;
                             }
                             else
                             {
                                 strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                                 strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                                 FrmRptView FrmRptView = new FrmRptView("Reports//PFWorking.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                 FrmRptView.Show();
                                 return;
                             }
                         }
                         else
                         {
                             MessageBox.Show("No records found", CompanyName);
                             return;
                         }
                     }
                 }


                 if (MdlAuto.StrReportVar == "Depreciation")
                 {
                     int Count = SW.ChkRecordsTwo(MdlAuto.StrTbName, "Month", CmbMonth.Text, "AccountYear", TxtYear.Text);
                     if (Count > 0)
                     {
                         strFormula = ("({Tbl_Depreciation.Month} = '") + CmbMonth.Text + "')";
                         strFormula = strFormula + " and ({Tbl_Depreciation.AccountYear}=" + TxtYear.Text + ")";
                         FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                         frmreport1.Show();
                         return;
                     }
                     else
                     {
                         MessageBox.Show("No records found", CompanyName);
                         return;
                     }
                 }
                 if (MdlAuto.StrReportVar == "LeaveRegister")
                 {
                     con = SW.SwotConnection();
                     con.Open();
                     string qry1 = "USPS_EmployeeUnRequestLeave";
                     SqlCommand cmd = new SqlCommand(qry1, con);
                     cmd.ExecuteNonQuery();
                     con.Close();
                 }
                 if (MdlAuto.StrReportVar == "RptTrailBals")
                 {
                     TrailBalance();
                     return;
                 }
                 else if (MdlAuto.StrReportVar == "RptTrailBals1")
                 {
                     TrailBalance1();
                     return;
                 }
                 else if (MdlAuto.StrReportVar == "RptTrailBalsOpen")
                 {
                     TrailBalanceOpen();
                     return;
                 }
                 else if (MdlAuto.StrReportVar == "RptProfitLoss")
                 {
                     profitandloss();
                     return;
                 }
                 else if (MdlAuto.StrReportVar == "RptBalance4Sheet")
                 {
                     BalanceSheet();
                     return;
                 }
                 if (MdlAuto.StrReportVar == "EPF" && OptParticular.Checked == true)
                 {
                     MdlAuto.StrTbName = "ViwEPFparticular";
                 }
                 else if (MdlAuto.StrReportVar == "EPF")
                 {
                     MdlAuto.StrTbName = "ViwEPF";
                 }
                 //if (MdlAuto.StrReportVar == "RptEsic" &&  OptParticular.Checked == true)
                 //{
                 //    if (txtOption.Text != "")
                 //    {
                 //        strFormula = ("({viwEsiReport.EmployeeCode}='" )+ txtOption.Text + "')";
                 //        FrmRptView FrmRptView = new FrmRptView("Reports//Esic.rpt", strFormula, "Bt", "", "", 0, "Esic");
                 //        FrmRptView.Show();
                 //        return;
                 //    }
                 //}


                 else if (MdlAuto.StrReportVar == "FGList")
                 {

                     con = SW.SwotConnection();
                     con.Open();
                     string qry1 = "USPI_FGList '" + Convert.ToString(txtOption.Text) + "','" + Convert.ToString(txtBased.Text) + "'";
                     SqlCommand cmd = new SqlCommand(qry1, con);
                     cmd.ExecuteNonQuery();
                     con.Close();


                     strFormula = ("({Tbl_FgList.LocationCode} = '") + txtOption.Text + "')";

                     if (txtBased.Text == "")
                     {
                         strFormula = ("({Tbl_FgList.LocationCode} = '") + txtOption.Text + "')";
                     }
                     else
                     {
                         strFormula = strFormula + "and" + ("({Tbl_FGList.ItemCode} = '") + txtBased.Text + "')";

                     }

                     FrmRptView FrmRptView = new FrmRptView("Reports//FGList.rpt", strFormula, "", "", "", 0, "FG List Details");
                     FrmRptView.Show();
                     return;
                 }
                 int Count1 = SW.ChkRecords(MdlAuto.StrTbName);
                 if (Count1 > 0)
                 {
                     if (OptAll.Checked == true)
                     {
                         if (MdlAuto.StrReportVar == "RptWorkOrder")
                         {
                             MdlAuto.StrRptName = "Reports//WorkOrderSumm.rpt";
                             MdlAuto.StrRptName1 = "Reports//WorkOrderSumm.rpt";
                         }
                         if (MdlAuto.StrReportVar == "Rptsalesregister")
                         {
                             MdlAuto.StrRptName = "Reports\\Salesregister.rpt";
                             MdlAuto.StrRptName1 = "Reports\\Salesregister.rpt";
                         }
                         //if (MdlAuto.StrReportVar == "Rptinvoice")
                         //{
                         //    MdlAuto.StrRptName = "Reports//InvoiceSummary.rpt";
                         //    MdlAuto.StrRptName1 = "Reports//InvoiceSummary.rpt";
                         //}
                         if (MdlAuto.StrReportVar == "RateSetting")
                         {
                             MdlAuto.StrRptName = "Reports//RateSettingSummary.rpt";
                             MdlAuto.StrRptName1 = "Reports//RateSettingSummary.rpt";
                         }
                         //if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                         //{
                         //    MdlAuto.StrRptName = "Reports//TimeSheetSummaryRpt.rpt";
                         //    MdlAuto.StrRptName1 = "Reports//TimeSheetSummaryRpt.rpt";
                         //}
                         if (MdlAuto.StrReportVar == "BomRpt")
                         {
                             BOMAll();
                             return;
                         }
                         if (MdlAuto.StrReportVar == "VendorMaster")
                         {
                             MdlAuto.StrRptName = "Reports//VendorMasterAll.rpt";
                             MdlAuto.StrRptName1 = "Reports//VendorMasterAll.rpt";
                         }
                         if (MdlAuto.StrReportVar == "ItemMaster")
                         {
                             MdlAuto.StrRptName = "Reports//ItemMasterAll.rpt";
                             MdlAuto.StrRptName1 = "Reports//ItemMasterAll.rpt";
                         }
                         if (MdlAuto.StrReportVar == "LoanSummary")
                         {
                             MdlAuto.StrRptName = "Reports\\LoanSumm.rpt";
                             MdlAuto.StrRptName1 = "Reports\\LoanSumm.rpt";
                         }
                         if (MdlAuto.StrReportVar == "RptCustRecpt")
                         {
                             MdlAuto.StrRptName = "Reports\\CustomerReceiptAll.rpt";
                             MdlAuto.StrRptName1 = "Reports\\CustomerReceiptAll.rpt";
                         }
                         if (StrRptDest == "Preview")
                         {
                             if (MdlAuto.StrReportVar == "Rptinvoice")
                             {
                                 strFormula = "{Tbl_InvoiceHt.CurrencyCode}='INR'";
                                 FrmRptView frmrep = new FrmRptView("Reports\\DomesticInvoice.rpt", strFormula, "all", "", "", 0, "");
                                 frmrep.Show();
                                 strFormula = "";

                                 strFormula = "{Tbl_InvoiceHt.CurrencyCode}<>'INR'";
                                 FrmRptView frmrep1 = new FrmRptView("Reports\\InternationalInvoice.rpt", strFormula, "all", "", "", 0, "");
                                 frmrep1.Show();
                                 strFormula = "";
                                 return;
                             }
                             else
                             {
                                 FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, "", "all", "", "", 0, "");
                                 frmrep.Show();
                             }
                         }
                         else if (StrRptDest == "Print")
                         {
                             if (MdlAuto.StrReportVar == "Rptinvoice")
                             {
                                 strFormula = "{Tbl_InvoiceHt.CurrencyCode}='INR'";
                                 FrmRptView frmrep = new FrmRptView("Reports\\DomesticInvoice.rpt", strFormula, "all", "", "", 0, "");
                                 frmrep.Show();
                                 strFormula = "";

                                 strFormula = "{Tbl_InvoiceHt.CurrencyCode}<>'INR'";
                                 FrmRptView frmrep1 = new FrmRptView("Reports\\InternationalInvoice.rpt", strFormula, "all", "", "", 0, "");
                                 frmrep1.Show();
                                 strFormula = "";
                                 return;
                             }
                             else
                             {
                                 FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, "", "all", "", "", 0, "");
                                 frmrep.Show();
                             }
                         }
                         if (MdlAuto.StrReportVar == "LeaveRegister")
                         {
                             FrmRptView frmrep = new FrmRptView("Reports\\LeaveRegisterNon.rpt", "", "all", "", "", 0, "");
                             frmrep.Show();
                         }
                     }
                     else if (OptParticular.Checked == true)
                     {
                         if (MdlAuto.StrReportVar == "RptWorkOrder")
                         {
                             if (txtOption.Text == "")
                             {
                                 MdlAuto.StrRptName = "Reports//WorkOrderSumm.rpt";
                                 MdlAuto.StrRptName1 = "Reports//WorkOrderSumm.rpt";
                             }
                             else
                             {
                                 MdlAuto.StrRptName = "Reports//WorkOrder.rpt";
                                 MdlAuto.StrRptName1 = "Reports//WorkOrder.rpt";
                             }
                         }
                         if (MdlAuto.StrReportVar == "LoanSummary")
                         {
                             if (txtOption.Text == "" && txtBased.Text == "")
                             {
                                 MdlAuto.StrRptName = "Reports\\LoanSumm.rpt";
                                 MdlAuto.StrRptName1 = "Reports\\LoanSumm.rpt";
                             }
                             else
                             {
                                 MdlAuto.StrRptName = "Reports\\LoanSummary.rpt";
                                 MdlAuto.StrRptName1 = "Reports\\LoanSummary.rpt";
                             }
                         }
                         if (MdlAuto.StrReportVar == "BomRpt")
                         {
                             BOMAll();
                             return;
                         }
                         if (MdlAuto.StrReportVar == "RptCustRecpt")
                         {
                             MdlAuto.StrRptName = "Reports\\CustReceipt.rpt";
                             MdlAuto.StrRptName1 = "Reports\\CustReceipt.rpt";
                         }
                         if (MdlAuto.StrReportVar == "BomRpt" && OptParticular.Checked == true)
                         {
                             MdlAuto.StrRptName = "Reports//Bom.rpt";
                             MdlAuto.StrRptName1 = "Reports//Bom.rpt";
                         }
                         if (MdlAuto.StrReportVar == "Rptinvoice")
                         {
                             //if (txtOption.Text == "")
                             //{
                             //    MdlAuto.StrRptName = "Reports//InvoiceSummary.rpt";
                             //    MdlAuto.StrRptName1 = "Reports//InvoiceSummary.rpt";
                             //}
                             //else
                             //{
                             //    MdlAuto.StrRptName = "Reports//DomesticInvoice.rpt";
                             //    MdlAuto.StrRptName1 = "Reports//DomesticInvoice.rpt";
                             //}
                         }
                         if (MdlAuto.StrReportVar == "RateSetting")
                         {
                             MdlAuto.StrRptName = "Reports//RateSetting.rpt";
                             MdlAuto.StrRptName1 = "Reports//RateSetting.rpt";
                         }
                         //if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                         //{
                         //    MdlAuto.StrRptName = "Reports//TimeSheetSummary.rpt";
                         //    MdlAuto.StrRptName1 = "Reports//TimeSheetSummary.rpt";
                         //}
                         if (MdlAuto.StrReportVar == "ItemMaster")
                         {
                             MdlAuto.StrRptName = "Reports//ItemMaster.rpt";
                             MdlAuto.StrRptName1 = "Reports//ItemMaster.rpt";
                         }
                         if (MdlAuto.StrReportVar == "VendorMaster")
                         {
                             MdlAuto.StrRptName = "Reports//VendorMaster.rpt";
                             MdlAuto.StrRptName1 = "Reports//VendorMaster.rpt";
                         }

                         if (StrRptDest == "Preview")
                         {
                             if (!string.IsNullOrEmpty(Convert.ToString((txtOption.Text.Trim()))))
                             {
                                 if (Convert.ToInt32(MdlAuto.intKeyType) == 0)
                                 {
                                     #region Account
                                     if (MdlAuto.StrReportVar == "RptGroup")
                                     {
                                         strFormula = ("({Tbl_MainGroupHeader.Code} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptDeletedVoucher")
                                     {
                                         if (ChkDeletedVoucher.Checked == true)
                                         {
                                             strFormula = ("({ViwDeletedVoucher.Flag} = '") + txtOption.Text + "')";
                                         }
                                         else if (ChkCanceledVoucher.Checked == true)
                                         {
                                             strFormula = ("({ViwCanceledVoucher.Flag} = '") + txtOption.Text + "')";
                                         }
                                         else if (ChkEditedVoucher.Checked == true)
                                         {
                                             strFormula = ("({ViwEditedVoucher.Flag} = '") + txtOption.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptAccount")
                                     {
                                         strFormula = ("({Tbl_Account.AccCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSubGroup")
                                     {
                                         strFormula = ("({Tbl_SubGroup.AccHead} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptMaster")
                                     {
                                         strFormula = ("({Tbl_Account.AccCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptOpenBls")
                                     {
                                         strFormula = ("({Tbl_Account.AccCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCustRecpt")
                                     {
                                         strFormula = ("({Tbl_CustomerReceiptHd.ReceiptNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptPurBill")
                                     {
                                         strFormula = ("({Tbl_PurchaseBillHd.VoucherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSuppPay")
                                     {
                                         strFormula = ("({Tbl_SupplierPaymentHt.PaymentNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCashRecept")
                                     {
                                         strFormula = ("({Tbl_CashReceiptHt.VocherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCashPay")
                                     {
                                         strFormula = ("({Tbl_CashPaymentHt.VocherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptBankRecpt")
                                     {
                                         strFormula = ("({Tbl_BankReceiptHt.VoucherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptBankPay")
                                     {
                                         strFormula = ("({Tbl_BankPaymentHt.VoucherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCredit")
                                     {
                                         strFormula = ("({Tbl_CreditNoteHt.CreditNoteNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptDebit")
                                     {
                                         strFormula = ("({Tbl_DebitNoteHt.DebitNoteNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptContra")
                                     {
                                         strFormula = ("({Tbl_ContraEntry.VoucherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptJournal")
                                     {
                                         strFormula = ("({Tbl_JournalHt .VocherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSystemJV")
                                     {
                                         strFormula = ("({Tbl_SystemJV.VoucherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "CashExpenseNO")
                                     {
                                         strFormula = ("({Tbl_CashExpenseHd.CashExpNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptReconClear")
                                     {
                                         strFormula = ("({Tbl_ReconciliationHd .AccountCode} = '") + txtOption.Text + "')";
                                         strFormula = strFormula + " and (Not isnull({Tbl_ReconciliationDt.ClearDate}) Or (totext({Tbl_ReconciliationDt.ClearDate})<>''))";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptReconNotClear")
                                     {
                                         strFormula = ("({ViwQAcReconBal .BankName} = '") + txtOption.Text + "')";
                                         //strFormula = strFormula + " and (isnull({Tbl_ReconciliationDt.ClearDate}) Or (totext({Tbl_ReconciliationDt.ClearDate})=''))";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSuppayable")
                                     {
                                         strFormula = ("({Tbl_PurchaseBillHd.PartyCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptOutPayments")
                                     {
                                         strFormula = ("({ViwOutPayments.PartyCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptOutReceipts")
                                     {
                                         strFormula = ("({ViwOutReceipts.CustomerCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptOutPaymentsDay")
                                     {
                                         strFormula = ("({ViwOutPayments.PartyCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "BomRpt")
                                     {
                                         strFormula = ("({Tbl_BOMHd.ItemCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptOutReceiptsDay")
                                     {
                                         strFormula = ("({ViwOutReceipts.CustomerCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "CSTPurchase")
                                     {
                                         strFormula = ("({ViwPurchaseBill.BillNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptRegister")
                                     {
                                         strFormula = ("({Tbl_PurchaseBillHd.PartyCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "BankInsCalc")
                                     {
                                         strFormula = ("({Tbl_InterestCalcHt.SINo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSupplierPayment")
                                     {
                                         strFormula = ("({Tbl_SupplierPaymentAdviseHd.EntryNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptFinal")
                                     {
                                         strFormula = ("({Tbl_FinalSettlementHt.FinalSettlementNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "ServicePORpt")
                                     {
                                         strFormula = ("({Tbl_ServicePOHd.ServicePoNo} = '") + txtOption.Text + "')";
                                     }

                                     #endregion

                                     #region Payroll
                                     else if (MdlAuto.StrReportVar == "RptLessthen8Hrs")
                                     {
                                         strFormula = ("({ViwAttendanceLessThen0730.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptEmployee")
                                     {
                                         strFormula = ("({Tbl_EmployeeMaster.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LeaveCalender")
                                     {
                                         strFormula = ("({Tbl_LeaveCalender.LeaveCalanderYear} = ") + txtOption.Text + ")";
                                     }
                                     else if (MdlAuto.StrReportVar == "NonWorkingSaturday")
                                     {
                                         strFormula = ("({Tbl_NonWorkingSaturday.CalanderYear} = ") + txtOption.Text + ")";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCSV")
                                     {
                                         strFormula = ("({Tbl_SalaryProcess .EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LeaveStatus")
                                     {
                                         DataTable dt = new DataTable();
                                         dt = BL.LeaveBalanceRpt(txtOption.Text);
                                         strFormula = ("({Tbl_LeaveBalanceRpt.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LoanSummary")
                                     {
                                         strFormula = ("({Tbl_LoanSplitUp.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "PayElementMapping")
                                     {
                                         strFormula = ("({Tbl_PayElementMapHt.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LeaveRequest")
                                     {
                                         strFormula = ("({Tbl_LeaveRequest.LeaveRequestNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LoanRequest")
                                     {
                                         strFormula = ("({Tbl_LoanRequest.LoanRequestNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "ResignationForm")
                                     {
                                         strFormula = ("({Tbl_ResignationApproval.ResignationNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LoanSplitUp")
                                     {
                                         strFormula = ("({Tbl_LoanSplitUp.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "AttendanceEntry")
                                     {
                                         strFormula = ("({Tbl_AttandanceEntry.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "CompensationSchedule")
                                     {
                                         DataTable dt = new DataTable();
                                         dt = BL.PayElementReport(txtOption.Text);
                                         strFormula = ("({Tbl_PayElementRpt.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LeaveRegister")
                                     {
                                         strFormula = ("({Tbl_TempLeaveRegister.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "PermissionRegister")
                                     {
                                         strFormula = ("({ViwPermissionRegister.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LoanDetails")
                                     {
                                         strFormula = ("({Tbl_LoanRequestApproval.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Form19")
                                     {
                                         strFormula = ("({Tbl_EmployeeMaster.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Form10C")
                                     {
                                         strFormula = ("({Tbl_EmployeeMaster.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Form13")
                                     {
                                         strFormula = ("({Tbl_EmployeeMaster.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "EPF")
                                     {
                                         strFormula = ("({ViwEPFparticular .EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Purchase

                                     else if (MdlAuto.StrReportVar == "Itemstock")
                                     {
                                         strFormula = ("({viwItemStkRpt.locationcode} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "IssueStock")
                                     {
                                         strFormula = ("({Tbl_ItemIssueStock.locationcode} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "VendorMaster")
                                     {
                                         strFormula = ("({Tbl_VendorHt.PartyCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "ItemMaster")
                                     {
                                         strFormula = ("({Tbl_ItemMaster.ItemCode} = '") + txtOption.Text + "')";
                                     }
                                     /////
                                     else if (MdlAuto.StrReportVar == "BomRpt")
                                     {
                                         strFormula = ("({Tbl_BOMHd.ItemCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "SupplierPO")
                                     {
                                         strFormula = ("({Tbl_POSupplierHd.LocationCode} = '") + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Sales
                                     else if (MdlAuto.StrReportVar == "InvoiceStk")
                                     {
                                         strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "Invoice")
                                     {
                                         strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "RptProject")
                                     {
                                         strFormula = ("({Tbl_ProjectMaster.ProjectCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptWorkOrder")
                                     {
                                         strFormula = ("({Tbl_WorkOrderHt.WorkOrderNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptinvoice")
                                     {
                                         strFormula = ("({Tbl_InvoiceHt.InvoiceNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptsalesregister")
                                     {
                                         if (txtOption.Text == "" && txtBased.Text != "")
                                         {
                                             strFormula = ("({ViwInvoiceSumProj.CustomerCode} = '") + txtOption.Text + "')";
                                         }
                                         else
                                         {
                                             strFormula = ("({ViwSalesRegister.CustomerCode} = '") + txtOption.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptsalesregisterCust")
                                     {
                                         strFormula = ("({ViwSalesRegister.CustomerCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptproductvssum")
                                     {
                                         strFormula = ("({viwprojectactualvsinvoice.ProjectCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "InvoiceSummery")
                                     {
                                         strFormula = ("({ViwInvSumm.ProjectCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptinvoiceVoucher")
                                     {
                                         strFormula = ("({Tbl_InvoiceHt.InvoiceNo} = '") + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Quality

                                     else if (MdlAuto.StrReportVar == "Inspection")
                                     {
                                         strFormula = ("({TBL_SUPPINSPHD.InspNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "SuppInspPnd")
                                     {
                                         strFormula = ("({VIWSUPPGRNPND.locationcode} = '") + txtOption.Text + "')";
                                     }

                                     #endregion

                                     #region Time Sheet
                                     else if (MdlAuto.StrReportVar == "WeeklyTimeSheet")
                                     {
                                         DataTable dt = new DataTable();
                                         dt = BL.WeeklyTimeSheetEntryNo(txtOption.Text, TxtWeekNo.Text, TxtYear.Text);
                                         if (dt.Rows.Count > 0)
                                         {
                                             strFormula = dt.Rows[0]["EntryNo"].ToString();
                                         }
                                         else
                                         {
                                             strFormula = "";
                                         }
                                         strFormula = ("({Tbl_WeeklyTimeSheetHt.EntryNo} = '") + strFormula + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RateSetting")
                                     {
                                         strFormula = ("({Tbl_RateSettingHt.ProjectCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                                     {
                                         strFormula = "";
                                         if (txtOption.Text != "")
                                         {
                                             strFormula = ("({Tbl_TimeSheetSummaryHt.TimeSheetNo} = '") + txtOption.Text + "')";
                                         }
                                         if (txtBased.Text != "")
                                         {
                                             strFormula = strFormula + "and" + ("({Tbl_TimeSheetSummaryHt.CustomerCode} = '") + txtBased.Text + "')";
                                         }
                                         if (TxtBase2.Text != "")
                                         {
                                             strFormula = strFormula + "and" + ("({Tbl_TimeSheetSummaryHt.ProjectCode} = '") + TxtBase2.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                                     {
                                         strFormula = ("({ViwEmployeeWorkedDet.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     #endregion

                                 }
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 1)
                                 {
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = ") + txtOption.Text + ")";
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 2)
                                 {
                                     //{TblInvoiceHd.InvoiceDate}=CDateTime (2009, 05, 15, 00, 00, 00)
                                     strFormula = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtOption.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Day) + ",00,00,00)");
                                 }
                             }
                             if (!string.IsNullOrEmpty(Convert.ToString(txtBased.Text.Trim())))
                             {
                                 if (string.IsNullOrEmpty(strFormula.Trim()))
                                 {
                                     #region Accounts
                                     if (MdlAuto.StrReportVar == "BankInsCalc")
                                     {
                                         strFormula = strFormula + " ({Tbl_InterestCalcHt.AccNo}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSupplierPayment")
                                     {
                                         strFormula = ("({Tbl_SupplierPaymentAdviseHd.EntryNo} = '") + txtOption.Text + "')";
                                     }

                                     #endregion

                                     #region Payroll
                                     else if (MdlAuto.StrReportVar == "LoanSummary")
                                     {
                                         strFormula = strFormula + " ({Tbl_LoanSplitUp.LoanRequestNo}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCSV")
                                     {
                                         strFormula = strFormula + " ({Tbl_SalaryProcess.EmployeeCode}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Sales

                                     else if (MdlAuto.StrReportVar == "RptWorkOrder")
                                     {
                                         strFormula = strFormula + " ({Tbl_WorkOrderHt.CustomerCode}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptinvoice")
                                     {
                                         strFormula = strFormula + " ({Tbl_InvoiceHt.ProjectCode}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptsalesregister")
                                     {
                                         if (txtOption.Text == "" && txtBased.Text != "")
                                         {
                                             strFormula = strFormula + " ({ViwInvoiceSumProj.ProjectCode}='" + txtBased.Text + "')";
                                         }
                                         else
                                         {
                                             strFormula = strFormula + " ({ViwSalesRegister.ProjectCode}='" + txtBased.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptproductvssum")
                                     {
                                         strFormula = strFormula + " ({viwprojectactualvsinvoice.InvoiceNo}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Time Sheet
                                     else if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                                     {
                                         strFormula = "";
                                         if (txtBased.Text != "")
                                         {
                                             strFormula = ("({Tbl_TimeSheetSummaryHt.CustomerCode} = '") + txtBased.Text + "')";
                                         }
                                         if (TxtBase2.Text != "")
                                         {
                                             strFormula = strFormula + "and" + ("({Tbl_TimeSheetSummaryHt.ProjectCode} = '") + TxtBase2.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                                     {
                                         strFormula = strFormula + " ({ViwEmployeeWorkedDet.MainProject}='" + txtBased.Text + "')";
                                     }
                                     #endregion


                                     #region Quality

                                     else if (MdlAuto.StrReportVar == "SuppInspPnd")
                                     {
                                         strFormula = ("({VIWSUPPGRNPND.SupplierCode} = '") + txtBased.Text + "')";
                                     }

                                     #endregion

                                     else if (MdlAuto.StrReportVar == "Itemstock")
                                     {
                                         strFormula = ("({viwItemStkRpt.Itemcode} = '") + txtBased.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "IssueStock")
                                     {
                                         strFormula = ("({Tbl_ItemIssueStock.Itemcode} = '") + txtBased.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "SupplierPO")
                                     {
                                         strFormula = ("({Tbl_POSupplierHd.SupCode} = '") + txtBased.Text + "')";
                                     }

                                     else if (Convert.ToInt32(MdlAuto.intBaseType) == 0)
                                     {
                                         strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = '") + txtBased.Text + "')";
                                     }
                                     else if (Convert.ToInt32(MdlAuto.intBaseType) == 1)
                                     {
                                         strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = ") + txtBased.Text + ")";
                                     }
                                     else if (Convert.ToInt32(MdlAuto.intBaseType) == 2)
                                     {
                                         strFormula = ("{" + MdlAuto.StrTbName + "." + MdlAuto.strBaseFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtBased.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Day) + ",00,00,00)");
                                     }
                                 }
                                 else
                                 {
                                     if (Convert.ToInt32(MdlAuto.intBaseType) == 0)
                                     {
                                         #region Accounts
                                         if (MdlAuto.StrReportVar == "BankInsCalc")
                                         {
                                             strFormula = strFormula + " and ({Tbl_InterestCalcHt.AccNo}='" + txtBased.Text + "')";
                                         }
                                         #endregion

                                         #region Payroll
                                         else if (MdlAuto.StrReportVar == "LoanSummary")
                                         {
                                             strFormula = strFormula + " and ({Tbl_LoanSplitUp.LoanRequestNo}='" + txtBased.Text + "')";
                                         }
                                         #endregion

                                         #region Sales
                                         else if (MdlAuto.StrReportVar == "RptWorkOrder")
                                         {
                                             strFormula = strFormula + " and ({Tbl_WorkOrderHt.CustomerCode}='" + txtBased.Text + "')";
                                         }
                                         else if (MdlAuto.StrReportVar == "Rptinvoice")
                                         {
                                             strFormula = strFormula + " and ({Tbl_InvoiceHt.ProjectCode}='" + txtBased.Text + "')";
                                         }
                                         else if (MdlAuto.StrReportVar == "Rptsalesregister")
                                         {
                                             if (txtOption.Text == "" && txtBased.Text != "")
                                             {
                                                 strFormula = strFormula + " and ({ViwInvoiceSumProj.ProjectCode}='" + txtBased.Text + "')";
                                             }
                                             else
                                             {
                                                 strFormula = strFormula + " and ({ViwSalesRegister.ProjectCode}='" + txtBased.Text + "')";
                                             }
                                         }
                                         else if (MdlAuto.StrReportVar == "Rptproductvssum")
                                         {
                                             strFormula = strFormula + " and ({viwprojectactualvsinvoice.InvoiceNo}='" + txtBased.Text + "')";
                                         }
                                         #endregion

                                         #region Time Sheet
                                         else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                                         {
                                             strFormula = strFormula + " and ({ViwEmployeeWorkedDet.MainProject}='" + txtBased.Text + "')";
                                         }
                                         #endregion

                                         #region Quality

                                         else if (MdlAuto.StrReportVar == "SuppInspPnd")
                                         {
                                             strFormula = ("({VIWSUPPGRNPND.SupplierCode} = '") + txtBased.Text + "')";
                                         }

                                         #endregion

                                         else if (MdlAuto.StrReportVar == "Itemstock")
                                         {
                                             strFormula = ("({viwItemStkRpt.Itemcode} = '") + txtBased.Text + "')";
                                         }

                                         else if (MdlAuto.StrReportVar == "IssueStock")
                                         {
                                             strFormula = ("({Tbl_ItemIssueStock.Itemcode} = '") + txtBased.Text + "')";
                                         }

                                         else if (MdlAuto.StrReportVar == "SupplierPO")
                                         {
                                             strFormula = ("({Tbl_POSupplierHd.SupCode} = '") + txtBased.Text + "')";
                                         }

                                     }
                                     else if (Convert.ToInt32(MdlAuto.intBaseType) == 1)
                                     {
                                         strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = ") + txtBased.Text + ")";
                                     }
                                     else if (Convert.ToInt32(MdlAuto.intBaseType) == 2)
                                     {
                                         strFormula = (strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.strBaseFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtBased.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Day) + ",00,00,00)");
                                     }
                                 }
                             }

                             /////// Master Particular///////////////

                             #region Payroll Master-Particular
                             if (MdlAuto.StrReportVar == "RptEmployee" && OptParticular.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//EmployeeRpt.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }


                             #endregion

                             #region Sales Master-Particular
                             else if (MdlAuto.StrReportVar == "RptProject" && OptParticular.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//ProjectMaster.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptSuppayable" && OptParticular.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//SupPayBill2.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }
                             #endregion

                             if (MdlAuto.StrReportVar == "Rptinvoice")
                             {
                                 SqlDataReader dr;
                                 con = SW.SwotConnection();
                                 con.Open();
                                 string qry = "SELECT ServiceTax  FROM Tbl_InvoiceHt where InvoiceNo='" + txtOption.Text + "'";
                                 cmd = new SqlCommand(qry, con);
                                 dr = cmd.ExecuteReader();
                                 while (dr.Read())
                                 {
                                     if (dr["ServiceTax"].ToString() == "0.00")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//InternationalInvoice.rpt", strFormula, "Bt", "", "", 0, "");
                                         frmrep1.Show();
                                         return;
                                     }
                                 }
                             }

                             if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                             {
                                 if (txtOption.Text != "")
                                 {
                                     String CTRNo = SW.SWGet_Name("CTRNo", "Tbl_TimeSheetSummaryHt", "TimeSheetNo", txtOption.Text);
                                     if (CTRNo != "" && CTRNo != null)
                                     {
                                         String NewstrFormula = " ({ViWTimeSheetSummaryMonthly.CTRNo}='" + CTRNo + "')";
                                         FrmRptView frmrep1 = new FrmRptView("Reports//MonthyTimeSheetSumm.rpt", NewstrFormula, "", "", "", 0, "");
                                         frmrep1.Show();
                                         FrmRptView frmrep2 = new FrmRptView("Reports//EmployeeWiseTimeSheet.rpt", NewstrFormula, "", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                 }
                             }
                         }
                         else if (StrRptDest == "Print")
                         {
                             if (!string.IsNullOrEmpty(Convert.ToString(txtOption.Text.Trim())))
                             {
                                 if (Convert.ToInt32(MdlAuto.intKeyType) == 0)
                                 {
                                     if ((MdlAuto.StrReportVar) == "matcatPo")
                                     {
                                         strFormula = ("({tbl_MaterialMaster.catcode1} = '") + txtOption.Text + "')";
                                     }

                                     #region Account
                                     if (MdlAuto.StrReportVar == "RptGroup")
                                     {
                                         strFormula = ("({Tbl_MainGroupHeader.Code} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptDeletedVoucher")
                                     {
                                         if (ChkDeletedVoucher.Checked == true)
                                         {
                                             strFormula = ("({ViwDeletedVoucher.Flag} = '") + txtOption.Text + "')";
                                         }
                                         else if (ChkCanceledVoucher.Checked == true)
                                         {
                                             strFormula = ("({ViwCanceledVoucher.Flag} = '") + txtOption.Text + "')";
                                         }
                                         else if (ChkEditedVoucher.Checked == true)
                                         {
                                             strFormula = ("({ViwEditedVoucher.Flag} = '") + txtOption.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptAccount")
                                     {
                                         strFormula = ("({Tbl_Account.AccCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSubGroup")
                                     {
                                         strFormula = ("({Tbl_SubGroup.AccHead} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptMaster")
                                     {
                                         strFormula = ("({Tbl_Account.AccCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptOpenBls")
                                     {
                                         strFormula = ("({Tbl_Account.AccCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCustRecpt")
                                     {
                                         strFormula = ("({Tbl_CustomerReceiptHd.ReceiptNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptPurBill")
                                     {
                                         strFormula = ("({Tbl_PurchaseBillHd.VoucherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSuppPay")
                                     {
                                         strFormula = ("({Tbl_SupplierPaymentHt.PaymentNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCashRecept")
                                     {
                                         strFormula = ("({Tbl_CashReceiptHt.VocherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCashPay")
                                     {
                                         strFormula = ("({Tbl_CashPaymentHt.VocherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptBankRecpt")
                                     {
                                         strFormula = ("({Tbl_BankReceiptHt.VoucherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptBankPay")
                                     {
                                         strFormula = ("({Tbl_BankPaymentHt.VoucherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCredit")
                                     {
                                         strFormula = ("({Tbl_CreditNoteHt.CreditNoteNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptDebit")
                                     {
                                         strFormula = ("({Tbl_DebitNoteHt.DebitNoteNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptContra")
                                     {
                                         strFormula = ("({Tbl_ContraEntry.VoucherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptJournal")
                                     {
                                         strFormula = ("({Tbl_JournalHt .VocherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSystemJV")
                                     {
                                         strFormula = ("({Tbl_SystemJV.VoucherNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptReconClear")
                                     {
                                         strFormula = ("({Tbl_ReconciliationHd .AccountCode} = '") + txtOption.Text + "')";
                                         strFormula = strFormula + " and (Not isnull({Tbl_ReconciliationDt.ClearDate}) Or (totext({Tbl_ReconciliationDt.ClearDate})<>''))";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptReconNotClear")
                                     {
                                         strFormula = ("({ViwQAcReconBal .BankName} = '") + txtOption.Text + "')";
                                         //strFormula = strFormula + " and (isnull({Tbl_ReconciliationDt.ClearDate}) Or (totext({Tbl_ReconciliationDt.ClearDate})=''))";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSuppayable")
                                     {
                                         strFormula = ("({Tbl_PurchaseBillHd.PartyCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptOutPayments")
                                     {
                                         strFormula = ("({ViwOutPayments.PartyCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptOutReceipts")
                                     {
                                         strFormula = ("({ViwOutReceipts.CustomerCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptOutPaymentsDay")
                                     {
                                         strFormula = ("({ViwOutPayments.PartyCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptOutReceiptsDay")
                                     {
                                         strFormula = ("({ViwOutReceipts.CustomerCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "CSTPurchase")
                                     {
                                         strFormula = ("({ViwPurchaseBill.BillNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptRegister")
                                     {
                                         strFormula = ("({Tbl_PurchaseBillHd.PartyCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "BankInsCalc")
                                     {
                                         strFormula = ("({Tbl_InterestCalcHt.SINo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptFinal")
                                     {
                                         strFormula = ("({Tbl_FinalSettlementHt.FinalSettlementNo} = '") + txtOption.Text + "')";
                                     }

                                     #endregion

                                     #region Payroll
                                     else if (MdlAuto.StrReportVar == "RptLessthen8Hrs")
                                     {
                                         strFormula = ("({ViwAttendanceLessThen0730.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptEmployee")
                                     {
                                         strFormula = ("({Tbl_EmployeeMaster.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LeaveCalender")
                                     {
                                         strFormula = ("({Tbl_LeaveCalender.LeaveCalanderYear} = ") + txtOption.Text + ")";
                                     }
                                     else if (MdlAuto.StrReportVar == "NonWorkingSaturday")
                                     {
                                         strFormula = ("({Tbl_NonWorkingSaturday.CalanderYear} = ") + txtOption.Text + ")";
                                     }
                                     else if (MdlAuto.StrReportVar == "LoanSummary")
                                     {
                                         strFormula = ("({Tbl_LoanSplitUp.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "PayElementMapping")
                                     {
                                         strFormula = ("({Tbl_PayElementMapHt.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LeaveRequest")
                                     {
                                         strFormula = ("({Tbl_LeaveRequest.LeaveRequestNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LoanRequest")
                                     {
                                         strFormula = ("({Tbl_LoanRequest.LoanRequestNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "ResignationForm")
                                     {
                                         strFormula = ("({Tbl_ResignationApproval.ResignationNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LoanSplitUp")
                                     {
                                         strFormula = ("({Tbl_LoanSplitUp.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "AttendanceEntry")
                                     {
                                         strFormula = ("({Tbl_AttandanceEntry.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "CompensationSchedule")
                                     {
                                         DataTable dt = new DataTable();
                                         dt = BL.PayElementReport(txtOption.Text);
                                         strFormula = ("({Tbl_PayElementRpt.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LeaveStatus")
                                     {
                                         DataTable dt = new DataTable();
                                         dt = BL.LeaveBalanceRpt(txtOption.Text);
                                         strFormula = ("({Tbl_LeaveBalanceRpt.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LeaveRegister")
                                     {
                                         strFormula = ("({Tbl_TempLeaveRegister.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "PermissionRegister")
                                     {
                                         strFormula = ("({ViwPermissionRegister.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LoanDetails")
                                     {
                                         strFormula = ("({Tbl_LoanRequestApproval.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Form19")
                                     {
                                         strFormula = ("({Tbl_EmployeeMaster.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Form10C")
                                     {
                                         strFormula = ("({Tbl_EmployeeMaster.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Form13")
                                     {
                                         strFormula = ("({Tbl_EmployeeMaster.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "EPF")
                                     {
                                         strFormula = ("({ViwEPFparticular .EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Purchase
                                     else if (MdlAuto.StrReportVar == "Itemstock")
                                     {
                                         strFormula = ("({viwItemStkRpt.locationcode} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "IssueStock")
                                     {
                                         strFormula = ("({Tbl_ItemIssueStock.locationcode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "VendorMaster")
                                     {
                                         strFormula = ("({Tbl_VendorHt.PartyCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "ItemMaster")
                                     {
                                         strFormula = ("({Tbl_ItemMaster.ItemCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "SupplierPO")
                                     {
                                         strFormula = ("({Tbl_POSupplierHd.LocationCode} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "SupplierPOAmendment")
                                     {
                                         strFormula = ("({Tbl_POSupplierAmdHd.PoAmdNo} = '") + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Sales

                                     else if (MdlAuto.StrReportVar == "InvoiceStk")
                                     {
                                         strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "Invoice")
                                     {
                                         strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "RptProject")
                                     {
                                         strFormula = ("({Tbl_ProjectMaster.ProjectCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptWorkOrder")
                                     {
                                         strFormula = ("({Tbl_WorkOrderHt.WorkOrderNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptinvoice")
                                     {
                                         strFormula = ("({Tbl_InvoiceHt.InvoiceNo} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptsalesregister")
                                     {
                                         if (txtOption.Text == "" && txtBased.Text != "")
                                         {
                                             strFormula = ("({ViwInvoiceSumProj.CustomerCode} = '") + txtOption.Text + "')";
                                         }
                                         else
                                         {
                                             strFormula = ("({ViwSalesRegister.CustomerCode} = '") + txtOption.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptsalesregisterCust")
                                     {
                                         strFormula = ("({ViwSalesRegister.CustomerCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptproductvssum")
                                     {
                                         strFormula = ("({viwprojectactualvsinvoice.ProjectCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "InvoiceSummery")
                                     {
                                         strFormula = ("({ViwInvSumm.ProjectCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptinvoiceVoucher")
                                     {
                                         strFormula = ("({Tbl_InvoiceHt.InvoiceNo} = '") + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Quality

                                     else if (MdlAuto.StrReportVar == "Inspection")
                                     {
                                         strFormula = ("({TBL_SUPPINSPHD.InspNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "SuppInspPnd")
                                     {
                                         strFormula = ("({VIWSUPPGRNPND.locationcode} = '") + txtOption.Text + "')";
                                     }

                                     #endregion

                                     #region Time Sheet
                                     else if (MdlAuto.StrReportVar == "WeeklyTimeSheet")
                                     {
                                         DataTable dt = new DataTable();
                                         dt = BL.WeeklyTimeSheetEntryNo(txtOption.Text, TxtWeekNo.Text, TxtYear.Text);

                                         if (dt.Rows.Count > 0)
                                         {
                                             strFormula = dt.Rows[0]["EntryNo"].ToString();
                                         }
                                         else
                                         {
                                             strFormula = "";
                                         }
                                         strFormula = ("({Tbl_WeeklyTimeSheetHt.EntryNo} = '") + strFormula + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RateSetting")
                                     {
                                         strFormula = ("({Tbl_RateSettingHt.ProjectCode} = '") + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                                     {
                                         strFormula = "";
                                         if (txtOption.Text != "")
                                         {
                                             strFormula = ("({Tbl_TimeSheetSummaryHt.TimeSheetNo} = '") + txtOption.Text + "')";
                                         }
                                         if (txtBased.Text != "")
                                         {
                                             strFormula = strFormula + "and" + ("({Tbl_TimeSheetSummaryHt.CustomerCode} = '") + txtBased.Text + "')";
                                         }
                                         if (TxtBase2.Text != "")
                                         {
                                             strFormula = strFormula + "and" + ("({Tbl_TimeSheetSummaryHt.ProjectCode} = '") + TxtBase2.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                                     {
                                         strFormula = ("({ViwEmployeeWorkedDet.EmployeeCode} = '") + txtOption.Text + "')";
                                     }
                                     #endregion


                                 }
                                 //else if (Convert.ToInt32(intKeyType) == 1)
                                 //{
                                 //    strFormula = (("({" + StrTbName + ".") + StrKeyFld + "} = ") + txtOption.Text + ")";
                                 //}
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 2)
                                 {
                                     //{TblInvoiceHd.InvoiceDate}=CDateTime (2009, 05, 15, 00, 00, 00)
                                     strFormula = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtOption.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Day) + ",00,00,00)");
                                 }
                             }
                             if (!string.IsNullOrEmpty(Convert.ToString(txtBased.Text.Trim())))
                             {
                                 if (string.IsNullOrEmpty(strFormula.Trim()))
                                 {
                                     #region Accounts
                                     if (MdlAuto.StrReportVar == "BankInsCalc")
                                     {
                                         strFormula = strFormula + " ({Tbl_InterestCalcHt.AccNo}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Payroll
                                     else if (MdlAuto.StrReportVar == "LoanSummary")
                                     {
                                         strFormula = strFormula + " ({Tbl_LoanSplitUp.LoanRequestNo}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Sales
                                     else if (MdlAuto.StrReportVar == "RptWorkOrder")
                                     {
                                         strFormula = strFormula + " ({Tbl_WorkOrderHt.CustomerCode}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptinvoice")
                                     {
                                         strFormula = strFormula + " ({Tbl_InvoiceHt.ProjectCode}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptsalesregister")
                                     {
                                         if (txtOption.Text == "" && txtBased.Text != "")
                                         {
                                             strFormula = strFormula + " ({ViwInvoiceSumProj.ProjectCode}='" + txtBased.Text + "')";
                                         }
                                         else
                                         {
                                             strFormula = strFormula + " ({ViwSalesRegister.ProjectCode}='" + txtBased.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptproductvssum")
                                     {
                                         strFormula = strFormula + " ({viwprojectactualvsinvoice.InvoiceNo}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Time Sheet
                                     else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                                     {
                                         strFormula = strFormula + " ({ViwEmployeeWorkedDet.MainProject}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Quality

                                     else if (MdlAuto.StrReportVar == "SuppInspPnd")
                                     {
                                         strFormula = ("({VIWSUPPGRNPND.SupplierCode} = '") + txtBased.Text + "')";
                                     }

                                     #endregion

                                     else if (MdlAuto.StrReportVar == "Itemstock")
                                     {
                                         strFormula = ("({viwItemStkRpt.Itemcode} = '") + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "IssueStock")
                                     {
                                         strFormula = ("({Tbl_ItemIssueStock.Itemcode} = '") + txtBased.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "SupplierPO")
                                     {
                                         strFormula = ("({Tbl_POSupplierHd.SupCode} = '") + txtBased.Text + "')";
                                     }


                                     else if (Convert.ToInt32(MdlAuto.intBaseType) == 0)
                                     {
                                         strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = '") + txtBased.Text + "')";
                                     }
                                     else if (Convert.ToInt32(MdlAuto.intBaseType) == 1)
                                     {
                                         strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = ") + txtBased.Text + ")";
                                     }
                                     else if (Convert.ToInt32(MdlAuto.intBaseType) == 2)
                                     {
                                         strFormula = ("{" + MdlAuto.StrTbName + "." + MdlAuto.strBaseFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtBased.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Day) + ",00,00,00)");
                                     }
                                 }
                                 else
                                 {
                                     if (Convert.ToInt32(MdlAuto.intBaseType) == 0)
                                     {
                                         #region Accounts
                                         if (MdlAuto.StrReportVar == "BankInsCalc")
                                         {
                                             strFormula = strFormula + " and ({Tbl_InterestCalcHt.AccNo}='" + txtBased.Text + "')";
                                         }
                                         #endregion

                                         #region Payroll
                                         else if (MdlAuto.StrReportVar == "LoanSummary")
                                         {
                                             strFormula = strFormula + " and ({Tbl_LoanSplitUp.LoanRequestNo}='" + txtBased.Text + "')";
                                         }
                                         #endregion

                                         #region Sales
                                         else if (MdlAuto.StrReportVar == "RptWorkOrder")
                                         {
                                             strFormula = strFormula + " and ({Tbl_WorkOrderHt.CustomerCode}='" + txtBased.Text + "')";
                                         }
                                         else if (MdlAuto.StrReportVar == "Rptinvoice")
                                         {
                                             strFormula = strFormula + " and ({Tbl_InvoiceHt.ProjectCode}='" + txtBased.Text + "')";
                                         }
                                         else if (MdlAuto.StrReportVar == "Rptsalesregister")
                                         {
                                             if (txtOption.Text == "" && txtBased.Text != "")
                                             {
                                                 strFormula = strFormula + " and ({ViwInvoiceSumProj.ProjectCode}='" + txtBased.Text + "')";
                                             }
                                             else
                                             {
                                                 strFormula = strFormula + " and ({ViwSalesRegister.ProjectCode}='" + txtBased.Text + "')";
                                             }
                                         }
                                         else if (MdlAuto.StrReportVar == "Rptproductvssum")
                                         {
                                             strFormula = strFormula + " and ({viwprojectactualvsinvoice.InvoiceNo}='" + txtBased.Text + "')";
                                         }
                                         #endregion

                                         #region Time Sheet
                                         else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                                         {
                                             strFormula = strFormula + " and ({ViwEmployeeWorkedDet.MainProject}='" + txtBased.Text + "')";
                                         }
                                         #endregion


                                         #region Quality

                                         else if (MdlAuto.StrReportVar == "SuppInspPnd")
                                         {
                                             strFormula = ("({VIWSUPPGRNPND.SupplierCode} = '") + txtBased.Text + "')";
                                         }

                                         #endregion

                                         else if (MdlAuto.StrReportVar == "Itemstock")
                                         {
                                             strFormula = ("({viwItemStkRpt.Itemcode} = '") + txtBased.Text + "')";
                                         }

                                         else if (MdlAuto.StrReportVar == "IssueStock")
                                         {
                                             strFormula = ("({Tbl_ItemIssueStock.Itemcode} = '") + txtBased.Text + "')";
                                         }

                                         else
                                         {
                                             strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = '") + txtBased.Text + "')";
                                         }
                                     }
                                     else if (Convert.ToInt32(MdlAuto.intBaseType) == 1)
                                     {
                                         strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = ") + txtBased.Text + ")";
                                     }
                                     else if (Convert.ToInt32(MdlAuto.intBaseType) == 2)
                                     {
                                         strFormula = (strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.strBaseFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtBased.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Day) + ",00,00,00)");
                                     }
                                 }
                             }


                             #region Payroll Master-Particular
                             if (MdlAuto.StrReportVar == "RptEmployee" && OptParticular.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//EmployeeRpt.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }
                             #endregion

                             #region Sales Master-Particular
                             else if (MdlAuto.StrReportVar == "RptProject" && OptParticular.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//ProjectMaster.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptSuppayable" && OptParticular.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//SupPayBill2.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "Itemstock" && OptParticular.Checked && txtBased.Text != "" && txtOption.Text != "")
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//ItemStockDetails.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }


                             else if (MdlAuto.StrReportVar == "Itemstock" && OptParticular.Checked && txtOption.Text != "")
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//ItemStockDetails.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "Itemstock" && OptParticular.Checked && txtBased.Text != "")
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//ItemWiseStock.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "IssueStock" && OptParticular.Checked == true)//&& txtBased.Text != "" && txtOption.Text != "")
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//IssueStock.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "Inspection" && OptParticular.Checked == true)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//SuppInspection.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "SuppInspPnd" && OptParticular.Checked == true) //&& txtBased.Text != "" && txtOption.Text != "")
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//supInspPnd.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "InvoiceStk" && OptParticular.Checked == true)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//InvoiceStkTrans.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "Invoice" && OptParticular.Checked == true)
                             {
                                 FrmRptView frmrep = new FrmRptView("Reports//Invoice.rpt", ("({Tbl_InvoiceHd.InvoiceNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();
                             }

                             else if (MdlAuto.StrReportVar == "Inspection" && OptParticular.Checked == true)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//SuppInspection.rpt", strFormula, "Bt", "", "", 0, "");
                                 frmreport1.Show();
                                 return;
                             }

                             #endregion

                             if (MdlAuto.StrReportVar == "Rptinvoice")
                             {
                                 SqlDataReader dr;
                                 con = SW.SwotConnection();
                                 con.Open();
                                 string qry = "SELECT ServiceTax  FROM Tbl_InvoiceHt where InvoiceNo='" + txtOption.Text + "'";
                                 cmd = new SqlCommand(qry, con);
                                 dr = cmd.ExecuteReader();
                                 while (dr.Read())
                                 {
                                     if (dr["ServiceTax"].ToString() == "0.00")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//InternationalInvoice.rpt", strFormula, "Bt", "", "", 0, "");
                                         frmrep1.Show();
                                         return;
                                     }
                                 }
                             }

                             if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                             {
                                 if (txtOption.Text != "")
                                 {
                                     String CTRNo = SW.SWGet_Name("CTRNo", "Tbl_TimeSheetSummaryHt", "TimeSheetNo", txtOption.Text);
                                     if (CTRNo != "" && CTRNo != null)
                                     {
                                         String NewstrFormula = " ({ViWTimeSheetSummaryMonthly.CTRNo}='" + CTRNo + "')";
                                         FrmRptView frmrep1 = new FrmRptView("Reports//MonthyTimeSheetSumm.rpt", NewstrFormula, "", "", "", 0, "");
                                         frmrep1.Show();
                                         FrmRptView frmrep2 = new FrmRptView("Reports//EmployeeWiseTimeSheet.rpt", NewstrFormula, "", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                 }
                             }
                         }
                         if (MdlAuto.StrReportVar == "LeaveRegister")
                         {
                             strFormula = ("({Tbl_EmployeeUnRequestLeaveDate.EmployeeCode} = '") + txtOption.Text + "')";
                             FrmRptView frmrep = new FrmRptView("Reports\\LeaveRegisterNon.rpt", strFormula, "all", "", "", 0, "");
                             frmrep.Show();
                         }
                         else if (MdlAuto.StrReportVar == "SupplierPO" && OptParticular.Checked == true)
                         {
                             if (TxtBase2.Text != "")
                             {
                                 String PoNoChk = SW.SWGet_Name("PONO", "Tbl_POSupplierAmdHd", "PONO", TxtBase2.Text);
                                 if (TxtBase2.Text == PoNoChk)
                                 {
                                     if (MessageBox.Show("This PoNo has been Moved to PoAmd Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.No)
                                     {
                                         return;
                                     }
                                 }
                                 String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                 String PONOApproved = SW.SWGet_Name("Status", "Tbl_POSupplierHd", "PoNo", TxtBase2.Text);
                                 if (ApprovedPoPrint == "Yes")
                                 {
                                     if (PONOApproved != "Approved")
                                     {
                                         MessageBox.Show("This PoNo has not been Approved");
                                         return;
                                     }
                                 }
                                 DataSet DS = new DataSet();
                                 DS = BL.Purchasesettingscreenselectdt("SupplierpoReport", "");
                                 int row = DS.Tables[0].Rows.Count;
                                 if (row > 0)
                                 {
                                     if (Convert.ToString(DS.Tables[0].Rows[0]["SupplierpoReport"]) == "Yes")
                                     {

                                         FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }

                                 }

                                 string TermsAMDPONO = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", TxtBase2.Text);
                                 string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", TxtBase2.Text);
                                 if (TermsAMDPONO != "")
                                 {
                                     FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep2.Show();
                                 }
                                 else if (TermsId != "" && TermsId != "0")
                                 {
                                     FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTransTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep2.Show();
                                 }
                                 else
                                 {
                                     FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTrans.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep2.Show();
                                 }
                                 return;

                             }
                             else
                             {
                                 DataSet DS = new DataSet();
                                 DS = BL.Purchasesettingscreenselectdt("SupplierpoReport", "");
                                 int row = DS.Tables[0].Rows.Count;
                                 if (row > 0)
                                 {
                                     if (Convert.ToString(DS.Tables[0].Rows[0]["SupplierpoReport"]) == "Yes")
                                     {

                                         FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", strFormula, "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }

                                 }

                                 string TermsAMDPONO = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", TxtBase2.Text);
                                 string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", TxtBase2.Text);
                                 if (TermsAMDPONO != "")
                                 {
                                     FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", strFormula, "Bt", "", "", 0, "");
                                     frmrep2.Show();
                                 }
                                 else if (TermsId != "" && TermsId != "0")
                                 {
                                     FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTransTerms.rpt", strFormula, "Bt", "", "", 0, "");
                                     frmrep2.Show();
                                 }
                                 else
                                 {
                                     FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTrans.rpt", strFormula, "Bt", "", "", 0, "");
                                     frmrep2.Show();
                                 }
                                 return;
                             }

                         }
                         else if (MdlAuto.StrReportVar == "SupplierSch" && OptParticular.Checked == true)
                         {
                             if (TxtBase2.Text != "")
                             {
                                 FrmRptView frmrep = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_SupplierScheduleHd.ScheduleNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();
                             }
                             else if (txtBased.Text != "")
                             {
                                 FrmRptView frmrep = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_SupplierScheduleHd.ScheduleMonth} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();
                             }
                             else
                             {
                                 DataSet DS = new DataSet();
                                 DS = BL.Purchasesettingscreenselectdt("SupplierpoReport", "");
                                 int row = DS.Tables[0].Rows.Count;
                                 if (row > 0)
                                 {
                                     if (Convert.ToString(DS.Tables[0].Rows[0]["SupplierpoReport"]) == "Yes")
                                     {

                                         FrmRptView frmrep1 = new FrmRptView("Reports//SupplierPOTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                         frmrep1.Show();
                                     }

                                 }

                                 string TermsAMDPONO = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", TxtBase2.Text);
                                 string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", TxtBase2.Text);
                                 if (TermsAMDPONO != "")
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//SupplierPOTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep1.Show();
                                 }
                                 else if (TermsId != "" && TermsId != "0")
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoTransTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep1.Show();
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//SuppPoTrans.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep.Show();
                                 }
                                 return;
                             }

                         }
                         else if (MdlAuto.StrReportVar == "SupplierSch" && OptParticular.Checked == true)
                         {
                             FrmRptView frmrep = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_SupplierScheduleHd.ScheduleNo} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                             frmrep.Show();

                             //FrmRptView frmrep = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_Posupschedule.ScheduleNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                             //frmrep.Show();
                             //FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                             //frmrep1.Show();
                             return;
                         }

                         else if (MdlAuto.StrReportVar == "SupplierSchAmd" && OptParticular.Checked == true)
                         {
                             FrmRptView frmreport1 = new FrmRptView("Reports//SuppPoScheduleAmd.rpt", strFormula, "Bt", "", "", 0, "");
                             frmreport1.Show();
                             return;
                         }

                         //else if (MdlAuto.StrReportVar == "SupplierSchAmd" && OptParticular.Checked == true)
                         //{
                         //    FrmRptView frmrep = new FrmRptView("Reports//SuppPoScheduleAmd.rpt", ("({Tbl_SupSchAmdHd.SchAmdNo} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                         //    frmrep.Show();


                         //    return;
                         //}
                         else if (MdlAuto.StrReportVar == "SubConSch" && OptParticular.Checked == true)
                         {
                             if (TxtBase2.Text != "")
                             {
                                 FrmRptView frmrep = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.ScheduleNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();
                             }
                             else if (txtBased.Text != "")
                             {
                                 FrmRptView frmrep = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.SchMonth} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();
                             }
                             else
                             {
                                 FrmRptView frmrep = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.SubContractCode} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();
                             }
                             /*
                             FrmRptView frmrep = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.ScheduleNo} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                             frmrep.Show();*/
                             //FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                             //frmrep1.Show();
                             return;
                         }
                         else if (MdlAuto.StrReportVar == "SubConSchAmd" && OptParticular.Checked == true)
                         {
                             if (TxtBase2.Text != "")
                             {
                                 FrmRptView frmrep = new FrmRptView("Reports//SubConScheduleAmd.rpt", ("({ViwSubConCrystal.SubConPoSchAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();
                             }
                             else if (txtBased.Text != "")
                             {
                                 FrmRptView frmrep = new FrmRptView("Reports//SubConScheduleAmd.rpt", ("({ViwSubConCrystal.SubContractCode} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();
                             }
                             else
                             {
                                 FrmRptView frmrep = new FrmRptView("Reports//SubConScheduleAmd.rpt", ("({ViwSubConCrystal.LocationCode} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();
                             }
                             /*
                             FrmRptView frmrep = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.ScheduleNo} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                             frmrep.Show();*/
                             //FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                             //frmrep1.Show();
                             return;
                         }
                         else if (MdlAuto.StrReportVar == "CashExpenseNO" && OptParticular.Checked == true)
                         {
                             FrmRptView frmrep = new FrmRptView("Reports//LEAVREQ.rpt", ("({Tbl_CashExpenseHd.CashExpNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                             frmrep.Show();
                             //FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                             //frmrep1.Show();
                             return;
                         }


                         else if (MdlAuto.StrReportVar == "SupplierPOAmendment" && OptParticular.Checked == true)
                         {
                             if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                             {
                                 FrmRptView frmrep = new FrmRptView("Reports//SuppPoAmendTerms.rpt", ("({Tbl_POSupplierAmdHd.PoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();

                             }


                             if (MdlAuto.CompanyName == "ANNAI ENTERPRISES" && StrRptDest == "Print")
                             {

                                 String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                 String PONOApproved = SW.SWGet_Name("Status", "Tbl_POSupplierAmdHd", "PoAmdNo", TxtBase2.Text);
                                 if (ApprovedPoPrint == "Yes")
                                 {
                                     if (PONOApproved != "Approved")
                                     {
                                         MessageBox.Show("This PoNo has not been Approved");
                                         return;
                                     }
                                 }
                                 DataSet DS = new DataSet();
                                 DS = BL.Purchasesettingscreenselectdt("SupplierpoReport", "");

                                 string TermsAMDPONON = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", TxtBase2.Text);
                                 string TermsPONO = SW.SWGet_Name("PoNo", "Tbl_POSupplierAmdHd", "PoAmdNo", TermsAMDPONON);
                                 BL.SUPPPOAMENCRYSTALRPT(TermsAMDPONON, TermsPONO, "SupplierPoAmdNew");

                                 FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoAmendTerms.rpt", ("({Tbl_POSupplierAmdHd.PoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 frmrep1.Show();

                             }

                             else
                             {
                                 String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                 String PONOApproved = SW.SWGet_Name("Status", "Tbl_POSupplierAmdHd", "PoAmdNo", TxtBase2.Text);
                                 if (ApprovedPoPrint == "Yes")
                                 {
                                     if (PONOApproved != "Approved")
                                     {
                                         MessageBox.Show("This PoNo has not been Approved");
                                         return;
                                     }
                                 }
                                 DataSet DS = new DataSet();
                                 DS = BL.Purchasesettingscreenselectdt("SupplierpoReport", "");

                                 string TermsAMDPONON = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", TxtBase2.Text);
                                 string TermsPONO = SW.SWGet_Name("PoNo", "Tbl_POSupplierAmdHd", "PoAmdNo", TermsAMDPONON);
                                 BL.SUPPPOAMENCRYSTALRPT(TermsAMDPONON, TermsPONO, "SupplierPoAmd");

                                 int row = DS.Tables[0].Rows.Count;
                                 if (row > 0)
                                 {
                                     if (Convert.ToString(DS.Tables[0].Rows[0]["SupplierpoReport"]) == "Yes")
                                     {

                                         FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoAmendTerms.rpt", ("({Tbl_POSupplierAmdHd.PoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                         frmrep1.Show();
                                     }

                                 }

                                 string TermsAMDPONO = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", TxtBase2.Text);

                                 if (TermsAMDPONO != "")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//SuppPoAmendTerms.rpt", ("({Tbl_POSupplierAmdHd.PoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep.Show();
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//SuppPoAmend.rpt", ("({Tbl_POSupplierAmdHd.PoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep.Show();
                                 }
                                 return;
                             }
                         }

                         else if (MdlAuto.StrReportVar == "Itemstock" && OptParticular.Checked && txtBased.Text != "" && txtOption.Text != "")
                         {
                             FrmRptView frmreport1 = new FrmRptView("Reports//ItemStockDetails.rpt", strFormula, "Bt", "", "", 0, "");
                             frmreport1.Show();
                             return;
                         }

                         else if (MdlAuto.StrReportVar == "Itemstock" && OptParticular.Checked && txtOption.Text != "")
                         {
                             FrmRptView frmreport1 = new FrmRptView("Reports//ItemStockDetails.rpt", strFormula, "Bt", "", "", 0, "");
                             frmreport1.Show();
                             return;
                         }

                         else if (MdlAuto.StrReportVar == "Itemstock" && OptParticular.Checked && txtBased.Text != "")
                         {
                             FrmRptView frmreport1 = new FrmRptView("Reports//ItemWiseStock.rpt", strFormula, "Bt", "", "", 0, "");
                             frmreport1.Show();
                             return;
                         }
                         else if (MdlAuto.StrReportVar == "IssueStock" && OptParticular.Checked == true)//&& txtBased.Text != "" && txtOption.Text != "")
                         {
                             FrmRptView frmreport1 = new FrmRptView("Reports//IssueStock.rpt", strFormula, "Bt", "", "", 0, "");
                             frmreport1.Show();
                             return;
                         }

                         else if (MdlAuto.StrReportVar == "Inspection" && OptParticular.Checked == true)
                         {
                             FrmRptView frmreport1 = new FrmRptView("Reports//SuppInspection.rpt", strFormula, "Bt", "", "", 0, "");
                             frmreport1.Show();
                             return;
                         }
                         else if (MdlAuto.StrReportVar == "SuppInspPnd" && OptParticular.Checked == true) //&& txtBased.Text != "" && txtOption.Text != "")
                         {
                             FrmRptView frmreport1 = new FrmRptView("Reports//supInspPnd.rpt", strFormula, "Bt", "", "", 0, "");
                             frmreport1.Show();
                             return;
                         }

                         else if (MdlAuto.StrReportVar == "InvoiceStk" && OptParticular.Checked == true)
                         {
                             FrmRptView frmreport1 = new FrmRptView("Reports//InvoiceStkTrans.rpt", strFormula, "Bt", "", "", 0, "");
                             frmreport1.Show();
                             return;
                         }

                         else if (MdlAuto.StrReportVar == "Invoice" && OptParticular.Checked == true)
                         {
                             FrmRptView frmrep = new FrmRptView("Reports//Invoice.rpt", ("({Tbl_InvoiceHd.InvoiceNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                             frmrep.Show();
                         }
                     }
                     else if (OptBetweenDates.Checked == true)
                     {
                         DateTime stdate = Convert.ToDateTime(txtdtfrom.Text);
                         DateTime enddate = Convert.ToDateTime(txtdtto.Text);


                         if (MdlAuto.StrReportVar == "RptMISTimeSheet")
                         {
                             if (txtOption.Text != "")
                             {
                                 MdlAuto.StrRptName = "Reports//ProjectWiseWorkedDetPat.rpt";
                                 MdlAuto.StrRptName1 = "Reports//ProjectWiseWorkedDetPat.rpt";
                             }
                             else
                             {
                                 MdlAuto.StrRptName = "Reports//EmployeeWiseWorkedDet.rpt";
                                 MdlAuto.StrRptName1 = "Reports//EmployeeWiseWorkedDet.rpt";
                             }
                         }
                         if (MdlAuto.StrReportVar == "LoanSummary")
                         {
                             if (txtOption.Text == "" && txtBased.Text == "")
                             {
                                 MdlAuto.StrRptName = "Reports\\LoanSumm.rpt";
                                 MdlAuto.StrRptName1 = "Reports\\LoanSumm.rpt";
                             }
                             else
                             {
                                 MdlAuto.StrRptName = "Reports\\LoanSummary.rpt";
                                 MdlAuto.StrRptName1 = "Reports\\LoanSummary.rpt";
                             }
                         }
                         if (MdlAuto.StrReportVar == "RptCustRecpt")
                         {
                             if (ChkCumulative.Checked == false)
                             {
                                 MdlAuto.StrRptName = "Reports\\CustReceipt.rpt";
                                 MdlAuto.StrRptName1 = "Reports\\CustReceipt.rpt";
                             }
                             else
                             {
                                 MdlAuto.StrRptName = "Reports\\CustomerReceiptAll.rpt";
                                 MdlAuto.StrRptName1 = "Reports\\CustomerReceiptAll.rpt";
                             }
                         }

                         #region Account

                         if (MdlAuto.StrReportVar == "RptCustRecpt")
                         {
                             strFormula = "({Tbl_CustomerReceiptHd.ReceiptDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_CustomerReceiptHd.ReceiptDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptDeletedVoucher")
                         {
                             if (ChkDeletedVoucher.Checked == true)
                             {
                                 strFormula = "({ViwDeletedVoucher.VoucherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwDeletedVoucher.VoucherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             }
                             else if (ChkCanceledVoucher.Checked == true)
                             {
                                 strFormula = "({ViwCanceledVoucher.VoucherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwCanceledVoucher.VoucherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             }
                             else if (ChkEditedVoucher.Checked == true)
                             {
                                 strFormula = "({ViwEditedVoucher.ModifiedDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwEditedVoucher.ModifiedDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             }
                         }
                         else if (MdlAuto.StrReportVar == "RptPurBill")
                         {
                             strFormula = "({Tbl_PurchaseBillHd.VoucherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_PurchaseBillHd.VoucherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if ((MdlAuto.StrReportVar == "Rptproductvssum"))
                         {
                             strFormula = "({viwprojectactualvsinvoice.InvoiceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {viwprojectactualvsinvoice.InvoiceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptSuppPay")
                         {
                             strFormula = "({Tbl_SupplierPaymentHt.PaymentDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_SupplierPaymentHt.PaymentDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptCashRecept")
                         {
                             strFormula = "({Tbl_CashReceiptHt.VocherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_CashReceiptHt.VocherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptCashPay")
                         {
                             strFormula = "({Tbl_CashPaymentHt.VocherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_CashPaymentHt.VocherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptBankRecpt")
                         {
                             strFormula = "({Tbl_BankReceiptHt.VoucherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_BankReceiptHt.VoucherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptBankPay")
                         {
                             strFormula = "({Tbl_BankPaymentHt.VoucherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_BankPaymentHt.VoucherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptCredit")
                         {
                             strFormula = "({Tbl_CreditNoteHt.CreditNoteDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_CreditNoteHt.CreditNoteDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptDebit")
                         {
                             strFormula = "({Tbl_DebitNoteHt.DebitNoteDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_DebitNoteHt.DebitNoteDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptContra")
                         {
                             strFormula = "({Tbl_ContraEntry.VoucherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ContraEntry.VoucherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptJournal")
                         {
                             strFormula = "({Tbl_JournalHt.VocherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_JournalHt.VocherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptSystemJV")
                         {
                             strFormula = "({Tbl_SystemJV.VoucherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_SystemJV.VoucherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptReconClear")
                         {
                             strFormula = "({Tbl_ReconciliationHd.SlDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ReconciliationHd.SlDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             strFormula = strFormula + " and (Not isnull({Tbl_ReconciliationDt.ClearDate}) Or (totext({Tbl_ReconciliationDt.ClearDate})<>''))";
                         }
                         else if (MdlAuto.StrReportVar == "RptReconNotClear")
                         {
                             strFormula = "({Tbl_ReconciliationHd.SlDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ReconciliationHd.SlDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             strFormula = strFormula + " and (isnull({Tbl_ReconciliationDt.ClearDate}) Or (totext({Tbl_ReconciliationDt.ClearDate})=''))";
                         }
                         else if (MdlAuto.StrReportVar == "RptSuppayable")
                         {
                             strFormula = "({Tbl_PurchaseBillHd.BillDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_PurchaseBillHd.BillDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptOutPayments")
                         {
                             strFormula = "({ViwOutPayments.BillDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwOutPayments.BillDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptOutReceipts")
                         {
                             strFormula = "({ViwOutReceipts.InvoiceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwOutReceipts.InvoiceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptOutPaymentsDay")
                         {
                             strFormula = "({ViwOutPayments.BillDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwOutPayments.BillDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptOutReceiptsDay")
                         {
                             strFormula = "({ViwOutReceipts.InvoiceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwOutReceipts.InvoiceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "CSTpurchase")
                         {
                             strFormula = "({ViwPurchaseBill.BillDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwPurchaseBill.BillDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }
                         else if (MdlAuto.StrReportVar == "RptRegister")
                         {
                             strFormula = "({Tbl_PurchaseBillHd.BillDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_PurchaseBillHd.BillDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "BankInsCalc")
                         {
                             strFormula = "({Tbl_InterestCalcHt.SIDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_InterestCalcHt.SIDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }

                         else if (MdlAuto.StrReportVar == "ServiseTaxPay")
                         {
                             strFormula = "({Tbl_ServiceTaxPayment.SiDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ServiceTaxPayment.SiDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }

                         else if (MdlAuto.StrReportVar == "RptSupplierPayment")
                         {
                             strFormula = "({Tbl_SupplierPaymentAdviseHd.EntryDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_SupplierPaymentAdviseHd.EntryDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptFinal")
                         {
                             strFormula = "({Tbl_FinalSettlementHt.FinalSettlementDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_FinalSettlementHt.FinalSettlementDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }


                         #endregion

                         #region Payroll
                         else if (MdlAuto.StrReportVar == "RptLessthen8Hrs")
                         {
                             strFormula = "({ViwAttendanceLessThen0730.AttendanceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwAttendanceLessThen0730.AttendanceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "LeaveRequest")
                         {
                             strFormula = "({Tbl_LeaveRequest.LeaveRequestDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_LeaveRequest.LeaveRequestDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }


                         else if (MdlAuto.StrReportVar == "LoanRequest")
                         {
                             strFormula = "({Tbl_LoanRequest.LoanRequestNo}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_LoanRequest.LoanRequestNo}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "LoanSummary")
                         {
                             if (txtOption.Text == "" && txtBased.Text == "")
                             {
                                 strFormula = "({ViwLoanSumm.LoanRequestDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwLoanSumm.LoanRequestDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             }
                             else
                             {
                                 strFormula = "({Tbl_LoanSplitUp.LoanRequestDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_LoanSplitUp.LoanRequestDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             }
                         }
                         else if (MdlAuto.StrReportVar == "AttendanceDetails" || MdlAuto.StrReportVar == "AttendanceDetailsEmp")
                         {
                             if (txtOption.Text == "")
                             {
                                 strFormula = "({ViwEmployeeAttendanceDet.AttendanceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwEmployeeAttendanceDet.AttendanceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             }
                             else
                             {
                                 strFormula = "({ViwEmployeeAttendanceDateDet.AttendanceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwEmployeeAttendanceDateDet.AttendanceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             }
                         }
                         else if (MdlAuto.StrReportVar == "PermissionRegister")
                         {
                             strFormula = "({ViwPermissionRegister.RequestDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwPermissionRegister.RequestDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }
                         else if (MdlAuto.StrReportVar == "ResignationForm")
                         {
                             strFormula = "({Tbl_ResignationApproval.ResignationDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ResignationApproval.ResignationDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "LoanDetails")
                         {
                             strFormula = "({Tbl_LoanRequestApproval.LoanRequestDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_LoanRequestApproval.LoanRequestDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         #endregion

                         #region Purchase
                         else if (MdlAuto.StrReportVar == "SupplierPO")
                         {
                             strFormula = "({Tbl_POSupplierHd.PoDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_POSupplierHd.poDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }
                         else if (MdlAuto.StrReportVar == "SupplierSch")
                         {
                             strFormula = "({Tbl_Posupschedule.ScheduleDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_Posupschedule.ScheduleDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }
                         else if (MdlAuto.StrReportVar == "SupplierSchAmd")
                         {
                             strFormula = "({Tbl_Posupschedule.ScheduleDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_Posupschedule.ScheduleDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }
                         else if (MdlAuto.StrReportVar == "SubConSch")
                         {
                             strFormula = "({Tbl_SubConPoSchHd.ScheduleDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_SubConPoSchHd.ScheduleDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }
                         else if (MdlAuto.StrReportVar == "SubConSchAmd")
                         {
                             strFormula = "({ViwSubConCrystal.SubConPoSchAmdDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_SubConPoSchHd.ScheduleDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }
                         else if (MdlAuto.StrReportVar == "CashExpenseNO")
                         {
                             strFormula = "({Tbl_CashExpenseHd.CashExpDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_CashExpenseHd.CashExpDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }
                         else if (MdlAuto.StrReportVar == "SupplierPOAmendment")
                         {
                             strFormula = "({Tbl_POSupplierAmdHd.PoAmdDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_POSupplierAmdHd.PoAmdDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }

                         #region Quality

                         else if (MdlAuto.StrReportVar == "Inspection")
                         {
                             strFormula = "({TBL_SUPPINSPHD.InspDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {TBL_SUPPINSPHD.InspDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";

                         }

                         else if (MdlAuto.StrReportVar == "SuppInspPnd")
                         {
                             strFormula = "({VIWSUPPGRNPND.GrnDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {VIWSUPPGRNPND.GrnDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";

                         }

                         #endregion

                         #endregion

                         #region Sales
                         else if (MdlAuto.StrReportVar == "RptWorkOrder")
                         {
                             if (txtOption.Text == "")
                             {
                                 MdlAuto.StrRptName = "Reports//WorkOrderSumm.rpt";
                                 MdlAuto.StrRptName1 = "Reports//WorkOrderSumm.rpt";
                             }
                             else
                             {
                                 MdlAuto.StrRptName = "Reports//WorkOrder.rpt";
                                 MdlAuto.StrRptName1 = "Reports//WorkOrder.rpt";
                             }
                             strFormula = "({Tbl_WorkOrderHt.WorkOrderDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_WorkOrderHt.WorkOrderDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "Rptinvoice")
                         {
                             //if (txtOption.Text == "")
                             //{
                             //    MdlAuto.StrRptName = "Reports//InvoiceSummary.rpt";
                             //    MdlAuto.StrRptName1 = "Reports//InvoiceSummary.rpt";
                             //}
                             //else
                             //{
                             //    MdlAuto.StrRptName = "Reports//DomesticInvoice.rpt";
                             //    MdlAuto.StrRptName1 = "Reports//DomesticInvoice.rpt";
                             //}
                             strFormula = "({Tbl_InvoiceHt.InvoiceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_InvoiceHt.InvoiceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "InvoiceStk")
                         {
                             strFormula = "({Tbl_InvoiceHd.InvoiceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_InvoiceHd.InvoiceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }
                         else if (MdlAuto.StrReportVar == "Invoice")
                         {
                             strFormula = "({Tbl_InvoiceHd.InvoiceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_InvoiceHd.InvoiceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                         }
                         else if ((MdlAuto.StrReportVar == "Rptsalesregister"))
                         {
                             if (txtOption.Text == "" && txtBased.Text != "")
                             {
                                 strFormula = "({ViwInvoiceSumProj.InvoiceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwInvoiceSumProj.InvoiceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             }
                             else
                             {
                                 strFormula = "({ViwSalesRegister.WorkOrderDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwSalesRegister.WorkOrderDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             }
                         }
                         else if (MdlAuto.StrReportVar == "RptsalesregisterCust")
                         {
                             strFormula = "({ViwSalesRegister.WorkOrderDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwSalesRegister.WorkOrderDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "Rptproductvssum")
                         {
                             strFormula = "({viwprojectactualvsinvoice.InvoiceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {viwprojectactualvsinvoice.InvoiceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "InvoiceSummery")
                         {
                             strFormula = "({ViwInvSumm.InvoiceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwInvSumm.InvoiceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptinvoiceVoucher")
                         {
                             strFormula = "({Tbl_InvoiceHt.InvoiceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_InvoiceHt.InvoiceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         #endregion

                         #region Time Sheeet
                         else if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                         {
                             //if (txtOption.Text == "")
                             //{
                             //    MdlAuto.StrRptName = "Reports//TimeSheetSummaryRpt.rpt";
                             //    MdlAuto.StrRptName1 = "Reports//TimeSheetSummaryRpt.rpt";
                             //}
                             //else
                             //{
                             //    MdlAuto.StrRptName = "Reports//TimeSheetSummary.rpt";
                             //    MdlAuto.StrRptName1 = "Reports//TimeSheetSummary.rpt";
                             //}
                             strFormula = "({Tbl_TimeSheetSummaryHt.TimeSheetDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_TimeSheetSummaryHt.TimeSheetDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RateSetting")
                         {
                             if (txtOption.Text == "" && txtBased.Text == "" && TxtBase2.Text == "")
                             {
                                 MdlAuto.StrRptName = "Reports//RateSettingSummary.rpt";
                                 MdlAuto.StrRptName1 = "Reports//RateSettingSummary.rpt";
                             }
                             else
                             {
                                 MdlAuto.StrRptName = "Reports//RateSetting.rpt";
                                 MdlAuto.StrRptName1 = "Reports//RateSetting.rpt";
                             }
                             strFormula = "({Tbl_RateSettingHt.RateSettingDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_RateSettingHt.RateSettingDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                         {
                             strFormula = "({ViwEmployeeWorkedDet.WorkedDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {ViwEmployeeWorkedDet.WorkedDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                         }
                         #endregion

                         else
                         {
                             strFormula = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                         }
                         if (StrRptDest == "Preview")
                         {
                             if (!string.IsNullOrEmpty(Convert.ToString(txtOption.Text.Trim())))
                             {
                                 if (Convert.ToInt32(MdlAuto.intKeyType) == 0)
                                 {
                                     #region Payroll
                                     if (MdlAuto.StrReportVar == "LoanSummary")
                                     {
                                         strFormula = strFormula + " and ({Tbl_LoanSplitUp.EmployeeCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "AttendanceDetails" || MdlAuto.StrReportVar == "AttendanceDetailsEmp")
                                     {
                                         if (txtOption.Text == "")
                                         {
                                             strFormula = strFormula + " and ({ViwEmployeeAttendanceDet.EmployeeCode} = '" + txtOption.Text + "')";
                                         }
                                         else
                                         {
                                             strFormula = strFormula + " and ({ViwEmployeeAttendanceDateDet.EmployeeCode} = '" + txtOption.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptLessthen8Hrs")
                                     {
                                         strFormula = strFormula + " and ({ViwAttendanceLessThen0730.EmployeeCode} = '" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LeaveRegister")
                                     {
                                         strFormula = strFormula + " and ({Tbl_TempLeaveRegister.EmployeeCode} = '" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "PermissionRegister")
                                     {
                                         strFormula = strFormula + " and ({ViwPermissionRegister.EmployeeCode} = '" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "ResignationForm")
                                     {
                                         strFormula = strFormula + " and ({Tbl_ResignationApproval.ResignationNo} = '" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LoanDetails")
                                     {
                                         strFormula = strFormula + " and ({Tbl_LoanRequestApproval.EmployeeCode} = '" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCSV")
                                     {
                                         strFormula = strFormula + " and ({Tbl_SalaryProcess.EmployeeCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "ServiseTaxPay")
                                     {
                                         strFormula = strFormula + " and ({Tbl_ServiceTaxPayment.SiNo}='" + txtOption.Text + "')";
                                     }





                                     #endregion

                                     # region Account
                                     else if (MdlAuto.StrReportVar == "RptBankPay")
                                     {
                                         strFormula = strFormula + " and ({Tbl_BankPaymentHt.PaidByCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptDeletedVoucher")
                                     {
                                         if (ChkDeletedVoucher.Checked == true)
                                         {
                                             strFormula = strFormula + " and ({ViwDeletedVoucher.Flag}='" + txtOption.Text + "')";
                                         }
                                         else if (ChkCanceledVoucher.Checked == true)
                                         {
                                             strFormula = strFormula + " and ({ViwCanceledVoucher.Flag}='" + txtOption.Text + "')";
                                         }
                                         else if (ChkEditedVoucher.Checked == true)
                                         {
                                             strFormula = strFormula + " and ({ViwEditedVoucher.Flag}='" + txtOption.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCashPay")
                                     {
                                         strFormula = strFormula + " and ({Tbl_CashPaymentHt.PaidByCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "CSTPurchase")
                                     {
                                         strFormula = strFormula + " and ({ViwPurchaseBill.BillNo}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptRegister")
                                     {
                                         strFormula = strFormula + " and ({Tbl_PurchaseBillHd.PartyCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptSuppayable")
                                     {
                                         strFormula = strFormula + " and ({Tbl_PurchaseBillHd.PartyCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "BankInsCalc")
                                     {
                                         strFormula = strFormula + " and ({Tbl_InterestCalcHt.SINo}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptFinal")
                                     {
                                         strFormula = strFormula + " and ({Tbl_FinalSettlementHt.FinalSettlementNo}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptReconClear")
                                     {
                                         strFormula = strFormula + " and ({Tbl_ReconciliationHd.AccountCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptReconNotClear")
                                     {
                                         strFormula = strFormula + " and ({Tbl_ReconciliationHd.AccountCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCustRecpt")
                                     {
                                         strFormula = strFormula + " and ({Tbl_CustomerReceiptHd.ProjectCode}='" + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Purchase
                                     else if (MdlAuto.StrReportVar == "SupplierPO")
                                     {
                                         strFormula = strFormula + " and ({Tbl_POSupplierHd.LocationCode}='" + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "SupplierPOAmendment")
                                     {
                                         strFormula = strFormula + " and ({Tbl_POSupplierAmdHd.PoAmdNo}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "ServicePORpt")
                                     {
                                         strFormula = "({[Tbl_ServicePOHd].ServicePoDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {[Tbl_ServicePOHd].ServicePoDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )";
                                     }
                                     #endregion

                                     #region Sales

                                     else if (MdlAuto.StrReportVar == "InvoiceStk")
                                     {
                                         strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "Invoice")
                                     {
                                         strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "RptWorkOrder")
                                     {
                                         strFormula = strFormula + " and ({Tbl_WorkOrderHt.WorkOrderNo}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptinvoice")
                                     {
                                         strFormula = strFormula + " and ({Tbl_InvoiceHt.InvoiceNo}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptsalesregister")
                                     {
                                         if (txtOption.Text == "" && txtBased.Text != "")
                                         {
                                             strFormula = strFormula + " and ({ViwInvoiceSumProj.CustomerCode}='" + txtOption.Text + "')";
                                         }
                                         else
                                         {
                                             strFormula = strFormula + " and ({ViwSalesRegister.CustomerCode}='" + txtOption.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptsalesregisterCust")
                                     {
                                         strFormula = strFormula + " and ({ViwSalesRegister.CustomerCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptproductvssum")
                                     {
                                         strFormula = strFormula + " and ({viwprojectactualvsinvoice.ProjectCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "InvoiceSummery")
                                     {
                                         strFormula = strFormula + " and ({ViwInvSumm.ProjectCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptinvoiceVoucher")
                                     {
                                         strFormula = strFormula + " and ({Tbl_InvoiceHt.InvoiceNo}='" + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Quality

                                     else if (MdlAuto.StrReportVar == "Inspection")
                                     {
                                         strFormula = ("({TBL_SUPPINSPHD.InspNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "SuppInspPnd")
                                     {
                                         strFormula = ("({VIWSUPPGRNPND.locationcode} = '") + txtOption.Text + "')";
                                     }

                                     #endregion

                                     #region Time Sheet
                                     else if (MdlAuto.StrReportVar == "RateSetting")
                                     {
                                         strFormula = strFormula + " and ({Tbl_RateSettingHt.ProjectCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                                     {
                                         strFormula = strFormula + " and ({ViwEmployeeWorkedDet.EmployeeCode}='" + txtOption.Text + "')";
                                     }
                                     #endregion

                                     else
                                     {
                                         strFormula = strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} = '" + txtOption.Text + "')";
                                     }
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 1)
                                 {
                                     strFormula = strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} = " + txtOption.Text + ")";
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 2)
                                 {
                                     strFormula = strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtOption.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Day) + ",00,00,00)";
                                 }
                             }
                             if (!string.IsNullOrEmpty(Convert.ToString(txtBased.Text.Trim())))
                             {
                                 if (Convert.ToInt32(MdlAuto.intBaseType) == 0)
                                 {
                                     #region Accounts
                                     if (MdlAuto.StrReportVar == "BankInsCalc")
                                     {
                                         strFormula = strFormula + " and ({Tbl_InterestCalcHt.AccNo}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "ServiseTaxPay")
                                     {
                                         strFormula = strFormula + " and ({Tbl_ServiceTaxPayment.SiNo} = '" + txtOption.Text + "')";
                                     }


                                     #endregion

                                     #region Payroll
                                     else if (MdlAuto.StrReportVar == "LoanSummary")
                                     {
                                         strFormula = strFormula + " and ({Tbl_LoanSplitUp.LoanRequestNo}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Sales
                                     else if (MdlAuto.StrReportVar == "RptWorkOrder")
                                     {
                                         strFormula = strFormula + " and ({Tbl_WorkOrderHt.CustomerCode}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptinvoice")
                                     {
                                         strFormula = strFormula + " and ({Tbl_InvoiceHt.ProjectCode}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptsalesregister")
                                     {
                                         if (txtOption.Text == "" && txtBased.Text != "")
                                         {
                                             strFormula = strFormula + " and ({ViwInvoiceSumProj.ProjectCode}='" + txtBased.Text + "')";
                                         }
                                         else
                                         {
                                             strFormula = strFormula + " and ({ViwSalesRegister.ProjectCode}='" + txtBased.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptproductvssum")
                                     {
                                         strFormula = strFormula + " and ({viwprojectactualvsinvoice.InvoiceNo}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Time Sheet
                                     else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                                     {
                                         strFormula = strFormula + " and ({ViwEmployeeWorkedDet.MainProject}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Quality

                                     else if (MdlAuto.StrReportVar == "SuppInspPnd")
                                     {
                                         strFormula = ("({VIWSUPPGRNPND.SupplierCode} = '") + txtBased.Text + "')";
                                     }

                                     #endregion

                                     else
                                     {
                                         strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = '") + txtBased.Text + "')";
                                     }
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intBaseType) == 1)
                                 {
                                     strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = ") + txtBased.Text + ")";
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intBaseType) == 2)
                                 {
                                     strFormula = (strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.strBaseFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtBased.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Day) + ",00,00,00)");
                                 }
                             }

                             #region  BetweenDate Summary
                             //if (MdlAuto.StrReportVar == "RptBankPay" && OptBetweenDates.Checked)
                             //{
                             //    FrmRptView frmreport1 = new FrmRptView("Reports//BankPaymentSum.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                             //    frmreport1.Show();
                             //    return;
                             //}
                             //else if (MdlAuto.StrReportVar == "RptCashPay" && OptBetweenDates.Checked)
                             //{
                             //    FrmRptView frmreport1 = new FrmRptView("Reports//CashPaymentSum.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                             //    frmreport1.Show();
                             //    return;
                             //}
                             if (MdlAuto.StrReportVar == "RptBankRecpt" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//BankReceipt.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptCashRecept" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//CashReceipt.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "SuppInspPnd" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//SupInspPnd.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "RptContra" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//Contra.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptCredit" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//CreditNote.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptDebit" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//debiltNote.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "RptCustRecpt" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptJournal" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//Journal.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptSuppayable" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//SupPayBill2.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             #endregion

                             if (MdlAuto.StrReportVar == "AttendanceDetails" || MdlAuto.StrReportVar == "AttendanceDetailsEmp")
                             {
                                 if (txtOption.Text == "")
                                 {
                                     MdlAuto.StrRptName = "Reports\\AttendanceDate.rpt";
                                 }
                                 else
                                 {
                                     MdlAuto.StrRptName = "Reports\\AttendanceEmployeeDate.rpt";
                                 }
                             }
                             if (txtOption.Text != "")
                             {
                                 if (MdlAuto.StrReportVar == "Rptinvoice")
                                 {
                                     SqlDataReader dr;
                                     con = SW.SwotConnection();
                                     con.Open();
                                     string qry = "SELECT ServiceTax  FROM Tbl_InvoiceHt where InvoiceNo='" + txtOption.Text + "'";
                                     cmd = new SqlCommand(qry, con);
                                     dr = cmd.ExecuteReader();
                                     while (dr.Read())
                                     {
                                         if (dr["ServiceTax"].ToString() == "0.00")
                                         {
                                             FrmRptView frmrep1 = new FrmRptView("Reports//InternationalInvoice.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                             frmrep1.Show();
                                             return;
                                         }
                                     }
                                 }
                             }
                             if (MdlAuto.StrReportVar == "RptDailyTimeSheet")
                             {
                                 String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                                 strFormula = strFormula + " and ({Tbl_DailyTimeSheetHt.EmployeeCode}='" + EmployeeCode + "')";
                             }
                             else if (MdlAuto.StrReportVar == "SupplierPO")
                             {

                                 if (TxtBase2.Text != "")
                                 {
                                     String PoNoChk = SW.SWGet_Name("PONO", "Tbl_POSupplierAmdHd", "PONO", TxtBase2.Text);
                                     if (TxtBase2.Text == PoNoChk)
                                     {
                                         if (MessageBox.Show("This PoNo has been Moved to PoAmd Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.No)
                                         {
                                             return;
                                         }
                                     }
                                     String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                     String PONOApproved = SW.SWGet_Name("Status", "Tbl_POSupplierHd", "PoNo", TxtBase2.Text);
                                     if (ApprovedPoPrint == "Yes")
                                     {
                                         if (PONOApproved != "Approved")
                                         {
                                             MessageBox.Show("This PoNo has not been Approved");
                                             return;
                                         }
                                     }
                                     DataSet DS = new DataSet();
                                     DS = BL.Purchasesettingscreenselectdt("SupplierpoReport", "");
                                     int row = DS.Tables[0].Rows.Count;
                                     if (row > 0)
                                     {
                                         if (Convert.ToString(DS.Tables[0].Rows[0]["SupplierpoReport"]) == "Yes")
                                         {

                                             FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                             frmrep2.Show();
                                         }

                                     }

                                     string TermsAMDPONO = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", TxtBase2.Text);
                                     string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", TxtBase2.Text);
                                     if (TermsAMDPONO != "")
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     else if (TermsId != "" && TermsId != "0")
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTransTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     else
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTrans.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     return;

                                 }
                                 else
                                 {
                                     DataSet DS = new DataSet();
                                     DS = BL.Purchasesettingscreenselectdt("SupplierpoReport", "");
                                     int row = DS.Tables[0].Rows.Count;
                                     if (row > 0)
                                     {
                                         if (Convert.ToString(DS.Tables[0].Rows[0]["SupplierpoReport"]) == "Yes")
                                         {

                                             FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", strFormula, "Bt", "", "", 0, "");
                                             frmrep2.Show();
                                         }

                                     }

                                     string TermsAMDPONO = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", TxtBase2.Text);
                                     string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", TxtBase2.Text);
                                     if (TermsAMDPONO != "")
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", strFormula, "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     else if (TermsId != "" && TermsId != "0")
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTransTerms.rpt", strFormula, "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     else
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTrans.rpt", strFormula, "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     return;
                                 }

                             }
                             else if (MdlAuto.StrReportVar == "SupplierPOAmendment")
                             {
                                 //String PoNoChk = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplieramdHd", "PoAmdNo", TxtBase2.Text);
                                 //if (txtOption.Text == PoNoChk)
                                 //{
                                 //    if (MessageBox.Show("This is PoAmdNo has been Moved to PoAmd Do you want Print the Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                 //    {
                                 //        FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoAmend.rpt", ("({Tbl_POSupplieramdHd.PoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 //        frmrep2.Show();
                                 //        //FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                 //        //frmrep1.Show();
                                 //        return;
                                 //    }
                                 //}
                                 //else
                                 //{
                                 //    FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoAmend.rpt", ("({Tbl_POSupplieramdHd.PoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 //    frmrep2.Show();
                                 //    return;
                                 //}

                                 string TermsAMDPONON = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", txtOption.Text);
                                 string TermsPONO = SW.SWGet_Name("PoNo", "Tbl_POSupplierAmdHd", "PoAmdNo", TermsAMDPONON);
                                 BL.SUPPPOAMENCRYSTALRPT(TermsAMDPONON, TermsPONO, "");
                                 FrmRptView frmrep3 = new FrmRptView("Reports//SuppPoAmend.rpt", ("({Tbl_POSupplierAmdHd.PoAmdNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                 frmrep3.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "SubConSch")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     FrmRptView frmrep4 = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.ScheduleNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep4.Show();
                                 }
                                 else if (txtBased.Text != "")
                                 {
                                     FrmRptView frmrep4 = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.SchMonth} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                                     frmrep4.Show();
                                 }
                                 else
                                 {
                                     FrmRptView frmrep4 = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.SubContractCode} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                     frmrep4.Show();
                                 }
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "SubConSchAmd")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     FrmRptView frmrep4 = new FrmRptView("Reports//SubConScheduleAmd.rpt", ("({ViwSubConCrystal.SubConPoSchAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep4.Show();
                                 }
                                 else if (txtBased.Text != "")
                                 {
                                     FrmRptView frmrep4 = new FrmRptView("Reports//SubConScheduleAmd.rpt", ("({ViwSubConCrystal.SubContractCode} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                                     frmrep4.Show();
                                 }
                                 else
                                 {
                                     FrmRptView frmrep4 = new FrmRptView("Reports//SubConScheduleAmd.rpt", ("({ViwSubConCrystal.LocationCode} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                     frmrep4.Show();
                                 }
                                 return;
                             }
                             FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                             frmrep.Show();

                             if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                             {
                                 if (txtOption.Text != "")
                                 {
                                     String CTRNo = SW.SWGet_Name("CTRNo", "Tbl_TimeSheetSummaryHt", "TimeSheetNo", txtOption.Text);
                                     if (CTRNo != "" && CTRNo != null)
                                     {
                                         String NewstrFormula = " ({ViWTimeSheetSummaryMonthly.CTRNo}='" + CTRNo + "')";
                                         FrmRptView frmrep1 = new FrmRptView("Reports//MonthyTimeSheetSumm.rpt", NewstrFormula, "", "", "", 0, "");
                                         frmrep1.Show();
                                         FrmRptView frmrep2 = new FrmRptView("Reports//EmployeeWiseTimeSheet.rpt", NewstrFormula, "", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                 }
                             }
                         }
                        
                         else if (StrRptDest == "Print")
                         {
                             if (!string.IsNullOrEmpty(Convert.ToString(txtOption.Text.Trim())))
                             {
                                 if (Convert.ToInt32(MdlAuto.intKeyType) == 0)
                                 {
                                     #region Payroll
                                     if (MdlAuto.StrReportVar == "LoanSummary")
                                     {
                                         strFormula = strFormula + " and ({Tbl_LoanSplitUp.EmployeeCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptLessthen8Hrs")
                                     {
                                         strFormula = strFormula + " and ({ViwAttendanceLessThen0730.EmployeeCode} = '" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "AttendanceDetails" || MdlAuto.StrReportVar == "AttendanceDetailsEmp")
                                     {
                                         if (txtOption.Text == "")
                                         {
                                             strFormula = strFormula + " and ({ViwEmployeeAttendanceDet.EmployeeCode} = '" + txtOption.Text + "')";
                                         }
                                         else
                                         {
                                             strFormula = strFormula + " and ({ViwEmployeeAttendanceDateDet.EmployeeCode} = '" + txtOption.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "LeaveRegister")
                                     {
                                         strFormula = strFormula + " and ({Tbl_TempLeaveRegister.EmployeeCode} = '" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "PermissionRegister")
                                     {
                                         strFormula = strFormula + " and ({ViwPermissionRegister.EmployeeCode} = '" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "ResignationForm")
                                     {
                                         strFormula = strFormula + " and ({Tbl_ResignationApproval.ResignationNo} = '" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "LoanDetails")
                                     {
                                         strFormula = strFormula + " and ({Tbl_LoanRequestApproval.EmployeeCode} = '" + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Purchase
                                     else if (MdlAuto.StrReportVar == "SupplierPO")
                                     {
                                         strFormula = strFormula + " and ({Tbl_POSupplierHd.LocationCode} = '" + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "SupplierPOAmendment")
                                     {
                                         strFormula = strFormula + " and ({Tbl_POSupplierAmdHd.PoAmdNo}='" + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "RptSuppayable")
                                     {
                                         strFormula = strFormula + " and ({Tbl_PurchaseBillHd.PartyCode}='" + txtOption.Text + "')";
                                     }
                                     #endregion

                                     # region Account
                                     else if (MdlAuto.StrReportVar == "RptBankPay")
                                     {
                                         strFormula = strFormula + " and ({Tbl_BankPaymentHt.PaidByCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptDeletedVoucher")
                                     {
                                         if (ChkDeletedVoucher.Checked == true)
                                         {
                                             strFormula = strFormula + " and ({ViwDeletedVoucher.Flag}='" + txtOption.Text + "')";
                                         }
                                         else if (ChkCanceledVoucher.Checked == true)
                                         {
                                             strFormula = strFormula + " and ({ViwCanceledVoucher.Flag}='" + txtOption.Text + "')";
                                         }
                                         else if (ChkEditedVoucher.Checked == true)
                                         {
                                             strFormula = strFormula + " and ({ViwEditedVoucher.Flag}='" + txtOption.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCashPay")
                                     {
                                         strFormula = strFormula + " and ({Tbl_CashPaymentHt.PaidByCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "CSTPurchase")
                                     {
                                         strFormula = strFormula + " and ({ViwPurchaseBill.BillNo}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptRegister")
                                     {
                                         strFormula = strFormula + " and ({Tbl_PurchaseBillHd.PartyCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "BankInsCalc")
                                     {
                                         strFormula = strFormula + " and ({Tbl_InterestCalcHt.SINo}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptFinal")
                                     {
                                         strFormula = strFormula + " and ({Tbl_FinalSettlementHt.FinalSettlementNo}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptReconClear")
                                     {
                                         strFormula = strFormula + " and ({Tbl_ReconciliationHd.AccountCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptReconNotClear")
                                     {
                                         strFormula = strFormula + " and ({Tbl_ReconciliationHd.AccountCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptCustRecpt")
                                     {
                                         strFormula = strFormula + " and ({Tbl_CustomerReceiptHd.ProjectCode}='" + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Sales

                                     else if (MdlAuto.StrReportVar == "InvoiceStk")
                                     {
                                         strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "Invoice")
                                     {
                                         strFormula = ("({Tbl_InvoiceHd.InvoiceNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "RptWorkOrder")
                                     {
                                         strFormula = strFormula + " and ({Tbl_WorkOrderHt.WorkOrderNo}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptinvoice")
                                     {
                                         strFormula = strFormula + " and ({Tbl_InvoiceHt.InvoiceNo}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptsalesregister")
                                     {
                                         if (txtOption.Text == "" && txtBased.Text != "")
                                         {
                                             strFormula = strFormula + " and ({ViwInvoiceSumProj.CustomerCode}='" + txtOption.Text + "')";
                                         }
                                         else
                                         {
                                             strFormula = strFormula + " and ({ViwSalesRegister.CustomerCode}='" + txtOption.Text + "')";
                                         }
                                     }
                                     else if (MdlAuto.StrReportVar == "RptsalesregisterCust")
                                     {
                                         strFormula = strFormula + " and ({ViwSalesRegister.CustomerCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptproductvssum")
                                     {
                                         strFormula = strFormula + " and ({viwprojectactualvsinvoice.ProjectCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "InvoiceSummery")
                                     {
                                         strFormula = strFormula + " and ({ViwInvSumm.ProjectCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptinvoiceVoucher")
                                     {
                                         strFormula = strFormula + " and ({Tbl_InvoiceHt.InvoiceNo}='" + txtOption.Text + "')";
                                     }
                                     #endregion

                                     #region Quality

                                     else if (MdlAuto.StrReportVar == "Inspection")
                                     {
                                         strFormula = ("({TBL_SUPPINSPHD.InspNo} = '") + txtOption.Text + "')";
                                     }

                                     else if (MdlAuto.StrReportVar == "SuppInspPnd")
                                     {
                                         strFormula = ("({VIWSUPPGRNPND.locationcode} = '") + txtOption.Text + "')";
                                     }

                                     #endregion

                                     #region Time Sheet
                                     else if (MdlAuto.StrReportVar == "RateSetting")
                                     {
                                         strFormula = strFormula + " and ({Tbl_RateSettingHt.ProjectCode}='" + txtOption.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                                     {
                                         strFormula = strFormula + " and ({ViwEmployeeWorkedDet.EmployeeCode}='" + txtOption.Text + "')";
                                     }
                                     #endregion

                                     else
                                     {
                                         strFormula = strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} = '" + txtOption.Text + "')";
                                     }
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 1)
                                 {
                                     strFormula = strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} = " + txtOption.Text + ")";
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 2)
                                 {
                                     strFormula = strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtOption.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Day) + ",00,00,00)";
                                 }
                             }
                             if (!string.IsNullOrEmpty(Convert.ToString(txtBased.Text.Trim())))
                             {
                                 if (Convert.ToInt32(MdlAuto.intBaseType) == 0)
                                 {
                                     #region Accounts
                                     if (MdlAuto.StrReportVar == "BankInsCalc")
                                     {
                                         strFormula = strFormula + " and ({Tbl_InterestCalcHt.AccNo}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Payroll
                                     else if (MdlAuto.StrReportVar == "LoanSummary")
                                     {
                                         strFormula = strFormula + " and ({Tbl_LoanSplitUp.LoanRequestNo}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Sales
                                     else if (MdlAuto.StrReportVar == "RptWorkOrder")
                                     {
                                         strFormula = strFormula + " and ({Tbl_WorkOrderHt.CustomerCode}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptinvoice")
                                     {
                                         strFormula = strFormula + " and ({Tbl_InvoiceHt.ProjectCode}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "ViwInvoiceSumProj")
                                     {
                                         strFormula = strFormula + " and ({ViwInvoiceSumProj.ProjectCode}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptproductvssum")
                                     {
                                         strFormula = strFormula + " and ({viwprojectactualvsinvoice.InvoiceNo}='" + txtBased.Text + "')";
                                     }
                                     else if (MdlAuto.StrReportVar == "Rptsalesregister")
                                     {
                                         if (txtOption.Text == "" && txtBased.Text != "")
                                         {
                                             strFormula = strFormula + " and ({ViwInvoiceSumProj.ProjectCode}='" + txtBased.Text + "')";
                                         }
                                         else
                                         {
                                             strFormula = strFormula + " and ({ViwSalesRegister.ProjectCode}='" + txtBased.Text + "')";
                                         }
                                     }
                                     #endregion

                                     #region Time Sheet
                                     else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                                     {
                                         strFormula = strFormula + " and ({ViwEmployeeWorkedDet.MainProject}='" + txtBased.Text + "')";
                                     }
                                     #endregion

                                     #region Quality

                                     else if (MdlAuto.StrReportVar == "SuppInspPnd")
                                     {
                                         strFormula = ("({VIWSUPPGRNPND.SupplierCode} = '") + txtBased.Text + "')";
                                     }

                                     #endregion

                                     else
                                     {
                                         strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = '") + txtBased.Text + "')";
                                     }
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intBaseType) == 1)
                                 {
                                     strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = ") + txtBased.Text + ")";
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intBaseType) == 2)
                                 {
                                     strFormula = (strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.strBaseFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtBased.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtBased.Text).Day) + ",00,00,00)");
                                 }
                             }

                             #region  BetweenDate Summary
                             //if (MdlAuto.StrReportVar == "RptBankPay" && OptBetweenDates.Checked)
                             //{
                             //    FrmRptView frmreport1 = new FrmRptView("Reports//BankPaymentSum.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                             //    frmreport1.Show();
                             //    return;
                             //}
                             //else if (MdlAuto.StrReportVar == "RptCashPay" && OptBetweenDates.Checked)
                             //{
                             //    FrmRptView frmreport1 = new FrmRptView("Reports//CashPaymentSum.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                             //    frmreport1.Show();
                             //    return;
                             //}
                             if (MdlAuto.StrReportVar == "RptBankRecpt" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//BankReceipt.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptCashRecept" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//CashReceipt.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptContra" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//Contra.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptCredit" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//CreditNote.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptDebit" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//debiltNote.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptCustRecpt" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName1, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptJournal" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//Journal.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "RptSuppayable" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//SupPayBill2.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "SuppInspPnd" && OptBetweenDates.Checked)
                             {
                                 FrmRptView frmreport1 = new FrmRptView("Reports//SupInspPnd.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmreport1.Show();
                                 return;
                             }

                             #endregion


                             if (MdlAuto.StrReportVar == "AttendanceDetails" || MdlAuto.StrReportVar == "AttendanceDetailsEmp")
                             {
                                 if (txtOption.Text == "")
                                 {
                                     MdlAuto.StrRptName1 = "Reports\\AttendanceDate.rpt";
                                 }
                                 else
                                 {
                                     MdlAuto.StrRptName1 = "Reports\\AttendanceEmployeeDate.rpt";
                                 }
                             }
                             if (txtOption.Text != "")
                             {
                                 if (MdlAuto.StrReportVar == "Rptinvoice")
                                 {
                                     SqlDataReader dr;
                                     con = SW.SwotConnection();
                                     con.Open();
                                     string qry = "SELECT ServiceTax  FROM Tbl_InvoiceHt where InvoiceNo='" + txtOption.Text + "'";
                                     cmd = new SqlCommand(qry, con);
                                     dr = cmd.ExecuteReader();
                                     while (dr.Read())
                                     {
                                         if (dr["ServiceTax"].ToString() == "0.00")
                                         {
                                             FrmRptView frmrep1 = new FrmRptView("Reports//InternationalInvoice.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                             frmrep1.Show();
                                             return;
                                         }
                                     }
                                 }
                             }
                             if (MdlAuto.StrReportVar == "RptDailyTimeSheet")
                             {
                                 String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                                 strFormula = strFormula + " and ({Tbl_DailyTimeSheetHt.EmployeeCode}='" + EmployeeCode + "')";
                             }
                             else if (MdlAuto.StrReportVar == "SupplierPO")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     String PoNoChk = SW.SWGet_Name("PONO", "Tbl_POSupplierAmdHd", "PONO", TxtBase2.Text);
                                     if (TxtBase2.Text == PoNoChk)
                                     {
                                         if (MessageBox.Show("This PoNo has been Moved to PoAmd Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.No)
                                         {
                                             return;
                                         }
                                     }
                                     String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                     String PONOApproved = SW.SWGet_Name("Status", "Tbl_POSupplierHd", "PoNo", TxtBase2.Text);
                                     if (ApprovedPoPrint == "Yes")
                                     {
                                         if (PONOApproved != "Approved")
                                         {
                                             MessageBox.Show("This PoNo has not been Approved");
                                             return;
                                         }
                                     }
                                     DataSet DS = new DataSet();
                                     DS = BL.Purchasesettingscreenselectdt("SupplierpoReport", "");
                                     int row = DS.Tables[0].Rows.Count;
                                     if (row > 0)
                                     {
                                         if (Convert.ToString(DS.Tables[0].Rows[0]["SupplierpoReport"]) == "Yes")
                                         {

                                             FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                             frmrep2.Show();
                                         }

                                     }

                                     string TermsAMDPONO = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", TxtBase2.Text);
                                     string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", TxtBase2.Text);
                                     if (TermsAMDPONO != "")
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     else if (TermsId != "" && TermsId != "0")
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTransTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     else
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTrans.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     return;

                                 }
                                 else
                                 {
                                     DataSet DS = new DataSet();
                                     DS = BL.Purchasesettingscreenselectdt("SupplierpoReport", "");
                                     int row = DS.Tables[0].Rows.Count;
                                     if (row > 0)
                                     {
                                         if (Convert.ToString(DS.Tables[0].Rows[0]["SupplierpoReport"]) == "Yes")
                                         {

                                             FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", strFormula, "Bt", "", "", 0, "");
                                             frmrep2.Show();
                                         }

                                     }

                                     string TermsAMDPONO = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", TxtBase2.Text);
                                     string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", TxtBase2.Text);
                                     if (TermsAMDPONO != "")
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SupplierPOTerms.rpt", strFormula, "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     else if (TermsId != "" && TermsId != "0")
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTransTerms.rpt", strFormula, "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     else
                                     {
                                         FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTrans.rpt", strFormula, "Bt", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                     return;
                                 }

                             }
                             else if (MdlAuto.StrReportVar == "SupplierPOAmendment")
                             {
                                 //String PoNoChk = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplieramdHd", "PoAmdNo", TxtBase2.Text);
                                 //if (txtOption.Text == PoNoChk)
                                 //{
                                 //    if (MessageBox.Show("This is PoNo has been Moved to PoAmd Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                 //    {
                                 //        FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTrans.rpt", ("({Tbl_POSupplieramdHd.PoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 //        frmrep2.Show();
                                 //        //FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                 //        //frmrep1.Show();
                                 //        return;
                                 //    }
                                 //}
                                 //else
                                 //{
                                 //    FrmRptView frmrep2 = new FrmRptView("Reports//SuppPoTrans.rpt", ("({Tbl_POSupplieramdHd.PoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 //    frmrep2.Show();
                                 //    return;
                                 //}

                                 string TermsAMDPONON = SW.SWGet_Name("PoAmdNo", "Tbl_POSupplierAmdTerms", "PoAmdNo", txtOption.Text);
                                 string TermsPONO = SW.SWGet_Name("PoNo", "Tbl_POSupplierAmdHd", "PoAmdNo", TermsAMDPONON);
                                 BL.SUPPPOAMENCRYSTALRPT(TermsAMDPONON, TermsPONO, "");

                                 FrmRptView frmrep7 = new FrmRptView(MdlAuto.StrRptName1, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmrep7.Show();
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "SupplierSch")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     FrmRptView frmrep4 = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_SupplierScheduleHd.ScheduleNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep4.Show();
                                 }
                                 else if (txtBased.Text != "")
                                 {
                                     FrmRptView frmrep4 = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_SupplierScheduleHd.ScheduleMonth} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                                     frmrep4.Show();
                                 }
                                 else
                                 {
                                     FrmRptView frmrep4 = new FrmRptView("Reports//SuppPoSchedule.rpt", ("({Tbl_SupplierScheduleHd.SupplierCode} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                     frmrep4.Show();
                                 }
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "SubConSch")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     FrmRptView frmrep7 = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.ScheduleNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep7.Show();
                                 }
                                 else if (txtBased.Text != "")
                                 {
                                     FrmRptView frmrep7 = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.SchMonth} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                                     frmrep7.Show();
                                 }
                                 else
                                 {
                                     FrmRptView frmrep7 = new FrmRptView("Reports//SubConSchedule.rpt", ("({Tbl_SubConPoSchHd.SubContractCode} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                     frmrep7.Show();
                                 }
                                 return;
                             }
                             else if (MdlAuto.StrReportVar == "SubConSchAmd")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     FrmRptView frmrep7 = new FrmRptView("Reports//SubConScheduleAmd.rpt", ("({ViwSubConCrystal.SubConPoSchAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep7.Show();
                                 }
                                 else if (txtBased.Text != "")
                                 {
                                     FrmRptView frmrep7 = new FrmRptView("Reports//SubConScheduleAmd.rpt", ("({ViwSubConCrystal.SubContractCode} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                                     frmrep7.Show();
                                 }
                                 else
                                 {
                                     FrmRptView frmrep7 = new FrmRptView("Reports//SubConScheduleAmd.rpt", ("({ViwSubConCrystal.LocationCode} = '") + txtOption.Text + "')", "Bt", "", "", 0, "");
                                     frmrep7.Show();
                                 }
                                 return;
                             }
                             FrmRptView frmrep44 = new FrmRptView(MdlAuto.StrRptName1, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                             frmrep44.Show();
                         }
                         if (MdlAuto.StrReportVar == "LeaveRegister")
                         {
                             strFormula = "({Tbl_EmployeeUnRequestLeaveDate.AbsentDates}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_EmployeeUnRequestLeaveDate.AbsentDates}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                             if (txtOption.Text != "")
                             {
                                 strFormula = strFormula + (" And ({Tbl_EmployeeUnRequestLeaveDate.EmployeeCode} = '") + txtOption.Text + "')";
                             }
                             FrmRptView frmrep55 = new FrmRptView("Reports\\LeaveRegisterNon.rpt", strFormula, "all", "", "", 0, "");
                             frmrep55.Show();

                             if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                             {
                                 if (txtOption.Text != "")
                                 {
                                     String CTRNo = SW.SWGet_Name("CTRNo", "Tbl_TimeSheetSummaryHt", "TimeSheetNo", txtOption.Text);
                                     if (CTRNo != "" && CTRNo != null)
                                     {
                                         String NewstrFormula = " ({ViWTimeSheetSummaryMonthly.CTRNo}='" + CTRNo + "')";
                                         FrmRptView frmrep1 = new FrmRptView("Reports//MonthyTimeSheetSumm.rpt", NewstrFormula, "", "", "", 0, "");
                                         frmrep1.Show();
                                         FrmRptView frmrep2 = new FrmRptView("Reports//EmployeeWiseTimeSheet.rpt", NewstrFormula, "", "", "", 0, "");
                                         frmrep2.Show();
                                     }
                                 }
                             }


                         }
                     }

                 }
                 else
                 {
                     MessageBox.Show("No records found", CompanyName);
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
        protected bool ValidateThis()
        {
            bool _ChkFlag = false;
            if (OptAll.Checked == true)
            {
                _ChkFlag = true;
            }

            if (MdlAuto.StrReportVar == "WeeklyTimeSheet")
            {
                _ChkFlag = true;
                if (TxtWeekNo.Text == "")
                {
                    MessageBox.Show("Week No Should Not be Empty", SW.SWMsgTitle);
                    _ChkFlag = false;
                }
                else if (TxtYear.Text == "")
                {
                    MessageBox.Show("Year Should Not be Empty", SW.SWMsgTitle);
                    _ChkFlag = false;
                }
                else if (txtOption.Text != "" && txtOption.Text != null)
                    _ChkFlag = true;
                else
                {
                    MessageBox.Show("Select the Code", SW.SWMsgTitle);
                    _ChkFlag = false;
                }
            }

            if (MdlAuto.StrReportVar == "RptEmployeeWorkedDetMonthly" || MdlAuto.StrReportVar=="Depreciation")
            {
                _ChkFlag = true;
                if (CmbMonth.Text == "")
                {
                    MessageBox.Show("Month Should Not be Empty", SW.SWMsgTitle);
                    _ChkFlag = false;
                }
                else if (TxtYear.Text == "")
                {
                    MessageBox.Show("Year Should Not be Empty", SW.SWMsgTitle);
                    _ChkFlag = false;
                }
            }

            if (MdlAuto.StrReportVar == "RptEmployeeAttendanceDet" || MdlAuto.StrReportVar == "OTClaim" || MdlAuto.StrReportVar == "OTClaimEmp"
                || MdlAuto.StrReportVar == "LateCountLOP" || MdlAuto.StrReportVar == "LOPDetails" || MdlAuto.StrReportVar == "SalaryTransferBank"
                || MdlAuto.StrReportVar == "ProfesstionalTax" || MdlAuto.StrReportVar == "RptSalaryProcess" || MdlAuto.StrReportVar == "PFEmployeeMaster" || MdlAuto.StrReportVar == "OTPermission")
            {
                _ChkFlag = true;
                if (CmbMonth.Text == "")
                {
                    MessageBox.Show("Month Should Not be Empty", SW.SWMsgTitle);
                    _ChkFlag = false;
                }
                else if (TxtYear.Text == "")
                {
                    MessageBox.Show("Year Should Not be Empty", SW.SWMsgTitle);
                    _ChkFlag = false;
                }
                else if (txtOption.Text != "" && txtOption.Text != null)
                {
                    _ChkFlag = true;
                }
                else
                {
                    if (MdlAuto.StrReportVar == "RptEmployeeAttendanceDet")
                    {
                        MessageBox.Show("Select the Code", SW.SWMsgTitle);
                        _ChkFlag = false;
                    }
                }
            }
            //Validating the TextBox While the Particular Selected
            else if (OptParticular.Checked == true)
            {
                if (txtOption.Text != "" && txtOption.Text != null)
                    _ChkFlag = true;
                else if(txtBased.Text != "" && txtBased.Text != null)
                    _ChkFlag = true;
                else if (TxtBase2.Text != "" && TxtBase2.Text != null)
                    _ChkFlag = true;
                else
                {
                    MessageBox.Show("Select the Code", SW.SWMsgTitle);
                    _ChkFlag = false;
                }
            }
            //Validating the Dates for the Between Dates
            else if (OptBetweenDates.Checked == true)
            {
                DateTime _DtFrom = Convert.ToDateTime(txtdtfrom.Text);
                DateTime _DtTo = Convert.ToDateTime(txtdtto.Text);
                if (_DtFrom <= _DtTo)
                    _ChkFlag = true;
                else
                {
                    MessageBox.Show("From Date Should Not be greater than the To Date", SW.SWMsgTitle);
                    _ChkFlag = false;
                }
            }

            return _ChkFlag;
        }
      
        public void CallSearchKeyName(string __KeyCode)
        {
            try
            {
                switch (__KeyCode)
                {
                    case "FrmRpt":
                        //VMComKeyCode(KeyName);
                        break; // TODO: might not be correct. Was : Exit Select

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

        #region "Call Search"
        public void Callsearch()
        {
            try
            {
                string StrSql = null;
                if (OptBetweenDates.Checked == true)
                {
                    #region Account 
                    if (MdlAuto.StrReportVar == "RptCustRecpt")
                    {
                        StrSql = "select distinct A.ProjectCode,ProjectName from Tbl_CustomerReceiptHd A,ViwProjectMaster B where A.ProjectCode=B.ProjectCode And ReceiptDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "A.ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptDeletedVoucher")
                    {
                        if (ChkDeletedVoucher.Checked == true)
                        {
                            StrSql = "select distinct Flag from ViwDeletedVoucher where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            SW.SWComSearch(StrSql, "", "Flag", "", this, "where", "Voucher Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (ChkCanceledVoucher.Checked == true)
                        {
                            StrSql = "select distinct Flag from ViwCanceledVoucher where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            SW.SWComSearch(StrSql, "", "Flag", "", this, "where", "Voucher Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (ChkEditedVoucher.Checked == true)
                        {
                            StrSql = "select distinct Flag from ViwEditedVoucher where ModifiedDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            SW.SWComSearch(StrSql, "", "Flag", "", this, "where", "Voucher Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "RptPurBill")
                    {
                        StrSql = "select distinct VoucherNo,VoucherDate,PartyCode,PartyName from Tbl_PurchaseBillHd where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "PartyCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptSuppPay")
                    {
                        StrSql = "select distinct PaymentNo,PaymentDate,SupplierCode,SupplierName from Tbl_SupplierPaymentHt where PaymentDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "PaymentNo", "PaymentDate", this, "where", "Payment No", "Payment Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "ServiseTaxPay")
                    {
                        StrSql = "select distinct SiNo,SiDate,FromDate,ToDate from Tbl_ServiceTaxPayment  where SiDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "SiNo", "SiDate", this, "where", "SINO", "SI Date", "Desc", "FromDate", "From Date", "ToDate", "To Date", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "RptCashRecept")
                    {
                        StrSql = "select distinct VocherNo,VocherDate,ReceivedByCode,ReceivedByName from Tbl_CashReceiptHt where VocherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "VocherNo", "VocherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "ReceivedByCode", "ReceivedBy Code", "ReceivedByName", "ReceivedBy Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptCashPay")
                    {
                        StrSql = "select distinct PaidByCode,PaidByName from Tbl_CashPaymentHt where VocherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "PaidByCode", "PaidByName", this, "where", "Account Code", "Account Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptBankRecpt")
                    {
                        StrSql = "select distinct VoucherNo,VoucherDate,DepositedCode,DepositedName from Tbl_BankReceiptHt where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "DepositedCode", "Deposited Code", "DepositedName", "Deposited Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptBankPay")
                    {
                        StrSql = "select distinct PaidByCode,PaidByName from Tbl_BankPaymentHt where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "PaidByCode", "PaidByName", this, "where", "Account Code", "Account Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptCredit")
                    {
                        StrSql = "select distinct CreditNoteNo,CreditNoteDate,CustomerCode,CustomerName from Tbl_CreditNoteHt where CreditNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "CreditNoteNo", "CreditNoteDate", this, "where", "Credit Note No", "Credit Note Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptDebit")
                    {
                        StrSql = "select distinct DebitNoteNo,DebitNoteDate,SupplierCode,SupplierName from Tbl_DebitNoteHt where DebitNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "DebitNoteNo", "DebitNoteDate", this, "where", "Debit Note No", "Debit Note Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptContra")
                    {
                        StrSql = "select distinct VoucherNo,VoucherDate from Tbl_ContraEntry where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptJournal")
                    {
                        StrSql = "select distinct VocherNo,VocherDate from Tbl_JournalHt where VocherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "VocherNo", "VocherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptSystemJV")
                    {
                        StrSql = "select distinct VoucherNo,VoucherDate from Tbl_SystemJV where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptReconClear")
                    {
                        StrSql = "select distinct A.AccountCode,A.AccountName from Tbl_ReconciliationHd A, Tbl_ReconciliationDt B Where A.SlNo=B.SlNo and B.ClearDate<>'' or B.ClearDate is not null And SlDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "A.AccountCode", "A.AccountName", this, "where", "Account Code", "Accoount Name", "Desc", "", "","", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptReconNotClear")
                    {
                        StrSql = "select distinct A.BankName,B.AccName from ViwQAcReconBal A, Tbl_CashBank B Where A.BankName=B.AccCode and B.Account='Bank A/C' And A.SlDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "A.BankName", "B.AccName", this, "where", "Bank Code", "Bank Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptSuppayable")
                    {
                        StrSql = "select distinct PartyCode,PartyName from Tbl_PurchaseBillHd where BillDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptOutReceipts")
                    {
                        StrSql = "select distinct CustomerCode,CustomerName from ViwOutReceipts where InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptOutPayments")
                    {
                        StrSql = "select distinct PartyCode,PartyName from ViwOutPayments where BillDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptOutReceiptsDay")
                    {
                        StrSql = "select distinct CustomerCode,CustomerName from ViwOutReceipts where InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptOutPaymentsDay")
                    {
                        StrSql = "select distinct PartyCode,PartyName from ViwOutPayments where BillDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CSTpurchase")
                    {
                        StrSql = "SELECT BillNo,BillDate,PurchaseOrderNo,PurchaseOrderDate,PartyName FROM ViwPurchaseBill Where BillDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "BillNo", "BillDate", this, "where", "Bill No", "Bill Date", "Desc", "PurchaseOrderNo", "Purchase Order No", "PurchaseOrderDate", "Purchase Order Date", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptTDSPayment")
                    {
                        StrSql = "SELECT VoucherNo,VoucherDate,TDSType FROM Tbl_TDSPaymentVoucherHd Where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "TDSType", "TDS Type", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptVatArrival")
                    {
                        StrSql = "SELECT VatNo,VatDate FROM Tbl_VatArrivalHd Where VatDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "VatNo", "VatDate", this, "where", "VAT No", "VAT Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptRegister")
                    {
                        StrSql = "select distinct PartyCode,PartyName from Tbl_PurchaseBillHd  where BillDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "PartyCode", "PartyName", this, "where", "Party Code", "Paty Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    
                     else if (MdlAuto.StrReportVar == "RptSupplierPayment")
                    {
                        StrSql = "select distinct EntryNo,EntryDt,SupplierCode,SupplierName from Tbl_SupplierPaymentAdviseHd  where EntryDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "EntryNo", "EntryDt", this, "where", "Entry No", "Entry Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                     }
                    else if (MdlAuto.StrReportVar == "BankInsCalc")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select SINo,SIDt from Tbl_InterestCalcHt where AccNo='" + txtBased.Text + "' and SIDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select SINo,SIDt From Tbl_InterestCalcHt where SIDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SINo", "SIDt", this, "where", "SI No", "SI Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct AccNo,AccName From Tbl_InterestCalcHt where SINo='" + txtOption.Text + "' and SIDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct AccNo,AccName From Tbl_InterestCalcHt where SIDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "AccNo", "AccName", this, "where", "Bank Account No", "Bank Account Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "RptFinal")
                    {
                        StrSql = "select distinct FinalSettlementNo,FinalSettlementDate,EmployeeCode from Tbl_FinalSettlementHt  where FinalSettlementDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "FinalSettlementNo", "FinalSettlementDate", this, "where", "Final SettlementNo", "FinalSettlement Date", "Desc", "EmployeeCode", "Employee Code", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Payroll
                    else if (MdlAuto.StrReportVar == "LoanSummary")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select A.EmployeeCode,EmployeeName from Tbl_LoanSplitUp A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode and LoanRequestNo='" + txtBased.Text + "' and LoanRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct A.EmployeeCode,EmployeeName From Tbl_LoanSplitUp A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode and LoanRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "A.EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct LoanRequestNo,LoanRequestDate From Tbl_LoanSplitUp where EmployeeCode='" + txtOption.Text + "' and LoanRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct LoanRequestNo,LoanRequestDate From Tbl_LoanSplitUp where LoanRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "LoanRequestNo", "LoanRequestDate", this, "where", "Loan Request No", "Loan Request Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "LeaveRequest")
                    {
                        StrSql = "select LeaveRequestNo,LeaveRequestDate from Tbl_LeaveRequest where LeaveRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "LeaveRequestNo", "LeaveRequestDate", this, "where", "Leave Request No", "Leave Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptLessthen8Hrs")
                    {
                        StrSql = "select distinct EmployeeCode,EmployeeName from ViwAttendanceLessThen0730 where AttendanceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "LoanRequest")
                    {
                        StrSql = "select LoanRequestNo,LoanRequestDate from Tbl_LoanRequest where LoanRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "LoanRequestNo", "LoanRequestDate", this, "where", "Loan Request No", "Loan Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "ResignationForm")
                    {
                        StrSql = "select ResignationNo,ResignationDate from Tbl_ResignationApproval where FinalFlag=1 and ResignationDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "ResignationNo", "ResignationDate", this, "where", "Resignation No", "Resignation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "AttendanceDetails")
                    {
                        if (txtOption.Text == "")
                        {
                            StrSql = "select distinct EmployeeCode,EmployeeName from ViwEmployeeAttendanceDet where AttendanceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        }
                        else
                        {
                            StrSql = "select distinct EmployeeCode,EmployeeName from ViwEmployeeAttendanceDateDet where AttendanceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        }
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "LeaveRegister")
                    {
                        StrSql = "select distinct EmployeeCode,EmployeeName from Tbl_TempLeaveRegister";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "OTClaim")
                    {
                        if (txtdtfrom.Text != "" && txtdtto.Text != "")
                        {
                            StrSql = "select distinct EmployeeCode,EmployeeName from ViwOTClaim where AttendanceDate Between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and (Status<>'' or Status<>null)";
                            SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "OTPermission")
                    {
                        if (txtdtfrom.Text != "" && txtdtto.Text != "")
                        {
                            StrSql = "select distinct EmployeeCode,EmployeeName from ViwOTPermissionRegister where AttendanceDate Between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and (Status<>'' or Status<>null)";
                            SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "PermissionRegister")
                    {
                        StrSql = "select distinct EmployeeCode,EmployeeName from ViwPermissionRegister where RequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "LoanDetails")
                    {
                        StrSql = "select A.EmployeeCode,EmployeeName from Tbl_LoanRequestApproval A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode and FinalFlag=1 and LoanRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "A.EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Purchase
                    else if (MdlAuto.StrReportVar == "SupplierPO")
                    {
                        String Approvepo1 = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");

                        if (Approvepo1 == "Yes")
                         {

                             if (Convert.ToInt32(strOptBase) == 0)
                             {
                                 if (txtBased.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SupCode='" + txtBased.Text + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SupCode='" + txtBased.Text + "'and a.PoNo='" + TxtBase2.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PoNo='" + TxtBase2.Text + "'";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 1)
                             {
                                 if (txtOption.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.Status='Approved' and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.Status='Approved' and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.Status='Approved' and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.PoNo='" + TxtBase2.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.Status='Approved' and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PoNo='" + TxtBase2.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 2)
                             {
                                 if (txtOption.Text == "" && txtBased.Text == "")
                                 {
                                     StrSql = "select distinct a.PoNo,a.PoDate from Tbl_POSupplierHd a  Where a.Status='Approved' and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' ";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text == "")
                                 {
                                     StrSql = "select distinct a.PoNo,a.PoDate from Tbl_POSupplierHd a  Where a.Status='Approved' and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text != "")
                                 {
                                     StrSql = "select distinct a.PoNo,a.PoDate from Tbl_POSupplierHd a  Where a.Status='Approved' and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.SupCode='" + txtBased.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && txtBased.Text != "")
                                 {
                                     StrSql = "select distinct a.PoNo,a.PoDate from Tbl_POSupplierHd a  Where a.Status='Approved' and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SupCode='" + txtBased.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.PoNo", "a.PoDate", this, "where", "PurchaseOrder No", "PurchaseOrder Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                         }
                         else
                         {
                             if (Convert.ToInt32(strOptBase) == 0)
                             {
                                 if (txtBased.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SupCode='" + txtBased.Text + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SupCode='" + txtBased.Text + "'and a.PoNo='" + TxtBase2.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PoNo='" + TxtBase2.Text + "'";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 1)
                             {
                                 if (txtOption.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.PoNo='" + TxtBase2.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PoNo='" + TxtBase2.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 2)
                             {
                                 if (txtOption.Text == "" && txtBased.Text == "")
                                 {
                                     StrSql = "select distinct a.PoNo,a.PoDate from Tbl_POSupplierHd a  Where a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' ";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text == "")
                                 {
                                     StrSql = "select distinct a.PoNo,a.PoDate from Tbl_POSupplierHd a  Where a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text != "")
                                 {
                                     StrSql = "select distinct a.PoNo,a.PoDate from Tbl_POSupplierHd a  Where a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.SupCode='" + txtBased.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && txtBased.Text != "")
                                 {
                                     StrSql = "select distinct a.PoNo,a.PoDate from Tbl_POSupplierHd a  Where a.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SupCode='" + txtBased.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.PoNo", "a.PoDate", this, "where", "PurchaseOrder No", "PurchaseOrder Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                         }
                    }
                    else if (MdlAuto.StrReportVar == "CashExpenseNO")
                    {
                        StrSql = "SELECT distinct a.CashExpNo,a.CashExpDate FROM Tbl_CashExpenseHd A inner join  Tbl_CashExpenseDt b  on a.CashExpNo=b.CashExpNo and a.CashExpDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "a.CashExpNo", "a.CashExpDate", this, "where", "Cash Expenses No", "Cash Expenses Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    //else if (MdlAuto.StrReportVar == "SupplierSch")
                    //{
                    //    StrSql = "select a.ScheduleNo,a.ScheduleDate from Tbl_Posupschedule a,Tbl_POSupplierHd b where a.PoNo=b.PoNo  and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                    //    SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}

                    else if (MdlAuto.StrReportVar == "SupplierSch")
                    {

                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.SupplierCode,b.PartyName from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and A.AccountYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.SupplierCode,b.PartyName from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and A.AccountYear ='" + MdlAuto.StrAccYear + "'  and a.ScheduleMonth='" + txtBased.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.SupplierCode,b.PartyName from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and A.AccountYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleMonth='" + txtBased.Text + "' and a.ScheduleNo='" + TxtBase2.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.SupplierCode,b.PartyName from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and A.AccountYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleNo='" + TxtBase2.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.SupplierCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct ScheduleMonth from Tbl_SupplierScheduleHd where AccountYear ='" + MdlAuto.StrAccYear + "' and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct ScheduleMonth from Tbl_SupplierScheduleHd where AccountYear ='" + MdlAuto.StrAccYear + "' and SupplierCode='" + txtOption.Text + "' and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct ScheduleMonth from Tbl_SupplierScheduleHd where AccountYear ='" + MdlAuto.StrAccYear + "' and SupplierCode='" + txtOption.Text + "' and ScheduleNo='" + TxtBase2.Text + "' and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct ScheduleMonth from Tbl_SupplierScheduleHd where AccountYear ='" + MdlAuto.StrAccYear + "' and ScheduleNo='" + TxtBase2.Text + "' and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ScheduleMonth", "", this, "where", "Schedule Month", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct a.ScheduleNo,a.ScheduleDate from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and  a.AccountYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct a.ScheduleNo,a.ScheduleDate from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and a.AccountYear ='" + MdlAuto.StrAccYear + "' and a.SupplierCode='" + txtOption.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "select distinct a.ScheduleNo,a.ScheduleDate from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and a.AccountYear ='" + MdlAuto.StrAccYear + "' and a.SupplierCode='" + txtOption.Text + "' and a.ScheduleMonth='" + txtBased.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "select distinct a.ScheduleNo,a.ScheduleDate from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and a.AccountYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleMonth='" + txtBased.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                    }


                    else if (MdlAuto.StrReportVar == "SupplierSchAmd")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.SuppCode,b.PartyName from Tbl_SupSchAmdHd a, Tbl_VendorHd b where a.SuppCode=b.PartyCode and a.SchAmdNo='" + txtBased.Text + "' and a.SchAmdDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.SuppCode,b.PartyName from Tbl_SupSchAmdHd a, Tbl_VendorHd b where a.SuppCode=b.PartyCode and a.SchAmdDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "A.SuppCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.ScheduleNo,a.ScheduleDate from Tbl_Posupschedule a,Tbl_POSupplierHd b,Tbl_SupSchAmdHd c where a.PoNo=b.PoNo  and a.ScheduleNo=c.SchAmdNo and c.SuppCode='" + txtOption.Text + "' and c.SchAmdDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.ScheduleNo,a.ScheduleDate from Tbl_Posupschedule a,Tbl_POSupplierHd b,Tbl_SupSchAmdHd c where a.PoNo=b.PoNo  and a.ScheduleNo=c.SchAmdNo and c.SchAmdDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    //else if (MdlAuto.StrReportVar == "SupplierSch")
                    //{
                    //    //StrSql = "select a.ScheduleNo,a.ScheduleDate from Tbl_Posupschedule a,Tbl_POSupplierHd b where a.PoNo=b.PoNo  and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                    //    //SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    StrSql = "select a.ScheduleNo,a.ScheduleDate from Tbl_Posupschedule a,Tbl_POSupplierHd b,Tbl_SupplierScheduleHd c where a.PoNo=b.PoNo  and a.ScheduleNo=c.ScheduleNo and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                    //    SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}
                    else if (MdlAuto.StrReportVar == "SubConSch")
                    {

                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode    and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode  and a.SchMonth='" + txtBased.Text + "'  and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode    and a.SchMonth='" + txtBased.Text + "' and a.ScheduleNo='" + TxtBase2.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode   and a.ScheduleNo='" + TxtBase2.Text + "'  and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.SubContractCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct SchMonth from Tbl_SubConPoSchHd where  ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct SchMonth from Tbl_SubConPoSchHd where SubContractCode='" + txtOption.Text + "'  and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct SchMonth from Tbl_SubConPoSchHd where  SubContractCode='" + txtOption.Text + "' and ScheduleNo='" + TxtBase2.Text + "'  and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct SchMonth from Tbl_SubConPoSchHd where ScheduleNo='" + TxtBase2.Text + "'  and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SchMonth", "", this, "where", "Schedule Month", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select  distinct a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo   and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "select  distinct a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo  and a.SubContractCode='" + txtOption.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "select  distinct a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo   and a.SubContractCode='" + txtOption.Text + "' and a.SchMonth='" + txtBased.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "select  distinct a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo  and a.SchMonth='" + txtBased.Text + "'  and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                    }
                    else if (MdlAuto.StrReportVar == "SubConSchAmd")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct LocationCode,LocationName from ViwSubConCrystal  where  SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct LocationCode,LocationName from ViwSubConCrystal  where  SubContractCode='" + txtBased.Text + "' and SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct LocationCode,LocationName from ViwSubConCrystal  where SubContractCode='" + txtBased.Text + "' and SubConPoSchAmdNo='" + TxtBase2.Text + "' and SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct LocationCode,LocationName from ViwSubConCrystal  where SubConPoSchAmdNo='" + TxtBase2.Text + "' and SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct SubContractCode,SubContractName from ViwSubConCrystal where  SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct SubContractCode,SubContractName from ViwSubConCrystal where  LocationCode='" + txtOption.Text + "' and SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct SubContractCode,SubContractName from ViwSubConCrystal where  LocationCode='" + txtOption.Text + "' and SubConPoSchAmdNo='" + TxtBase2.Text + "' and SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct SubContractCode,SubContractName from ViwSubConCrystal where  SubConPoSchAmdNo='" + TxtBase2.Text + "' and SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SubContractCode", "SubContractName", this, "where", "Party code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct SubConPoSchAmdNo,SubConPoSchAmdDate from ViwSubConCrystal where SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct SubConPoSchAmdNo,SubConPoSchAmdDate from ViwSubConCrystal where LocationCode='" + txtOption.Text + "' and SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "select distinct SubConPoSchAmdNo,SubConPoSchAmdDate from ViwSubConCrystal where LocationCode='" + txtOption.Text + "' and SubContractCode='" + txtBased.Text + "' and SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "select distinct SubConPoSchAmdNo,SubConPoSchAmdDate from ViwSubConCrystal where  SubContractCode='" + txtBased.Text + "' and SubConPoSchAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SubConPoSchAmdNo", "SubConPoSchAmdDate", this, "where", "ScheduleAmd No", "ScheduleAmd Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                    //else if (MdlAuto.StrReportVar == "SubConSch")
                    //{
                    //    StrSql = "select a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo  and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                    //    SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}

                    else if (MdlAuto.StrReportVar == "MDAREPORT")
                    {
                        StrSql = "select EntryNo,EntryDate from Tbl_MatdisAdviceHd and EntryDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "EntryNo", "EntryDate", this, "where", "EntryNo", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SupplierPOAmendment")
                    {
                        String Approvepo = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");

                        if (Approvepo == "Yes")
                        {
                            if (Convert.ToInt32(strOptBase) == 0)
                            {
                                if (txtBased.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                }
                                else if (txtBased.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SupCode='" + txtBased.Text + "'";
                                }
                                else if (txtBased.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SupCode='" + txtBased.Text + "'and a.PoAmdNo='" + TxtBase2.Text + "'";
                                }
                                else if (txtBased.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PoAmdNo='" + TxtBase2.Text + "'";
                                }
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 1)
                            {
                                if (txtOption.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierAmdHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.Status='Approved' and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierAmdHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.Status='Approved' and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierAmdHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.Status='Approved' and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.PoAmdNo='" + TxtBase2.Text + "' ";
                                }
                                else if (txtOption.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierAmdHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.Status='Approved' and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PoAmdNo='" + TxtBase2.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 2)
                            {
                                if (txtOption.Text == "" && txtBased.Text == "")
                                {
                                    StrSql = "select distinct b.PoNo,b.PoDate,a.PoAmdNo,a.PoAmdDate from Tbl_POSupplierAmdHd a,Tbl_PoSupplierHd b  Where a.PoNo=b.PoNo and a.Status='Approved' and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' ";
                                }
                                else if (txtOption.Text != "" && txtBased.Text == "")
                                {
                                    StrSql = "select distinct b.PoNo,b.PoDate,a.PoAmdNo,a.PoAmdDate from Tbl_POSupplierAmdHd a,Tbl_PoSupplierHd b  Where a.PoNo=b.PoNo and a.Status='Approved' and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && txtBased.Text != "")
                                {
                                    StrSql = "select distinct b.PoNo,b.PoDate,a.PoAmdNo,a.PoAmdDate from Tbl_POSupplierAmdHd a,Tbl_PoSupplierHd b  Where a.PoNo=b.PoNo and a.Status='Approved' and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.SupCode='" + txtBased.Text + "' ";
                                }
                                else if (txtOption.Text == "" && txtBased.Text != "")
                                {
                                    StrSql = "select distinct b.PoNo,b.PoDate,a.PoAmdNo,a.PoAmdDate from Tbl_POSupplierAmdHd a,Tbl_PoSupplierHd b  Where a.PoNo=b.PoNo and a.Status='Approved' and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SupCode='" + txtBased.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "b.PoNo", "b.PoDate", this, "where", "PurchaseOrder No", "PurchaseOrder Date", "Desc", "a.PoAmdNo", "PurchaseOrderAmendment No", "a.PoAmdDate", "PurchaseOrderAmendment Date", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            if (Convert.ToInt32(strOptBase) == 0)
                            {
                                if (txtBased.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                }
                                else if (txtBased.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SupCode='" + txtBased.Text + "'";
                                }
                                else if (txtBased.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SupCode='" + txtBased.Text + "'and a.PoAmdNo='" + TxtBase2.Text + "'";
                                }
                                else if (txtBased.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PoAmdNo='" + TxtBase2.Text + "'";
                                }
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 1)
                            {
                                if (txtOption.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierAmdHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierAmdHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierAmdHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.PoAmdNo='" + TxtBase2.Text + "' ";
                                }
                                else if (txtOption.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.SupCode,b.PartyName from Tbl_POSupplierAmdHd a left join Tbl_VendorHd b on a.SupCode=b.PartyCode where a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PoAmdNo='" + TxtBase2.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 2)
                            {
                                if (txtOption.Text == "" && txtBased.Text == "")
                                {
                                    StrSql = "select distinct b.PoNo,b.PoDate,a.PoAmdNo,a.PoAmdDate from Tbl_POSupplierAmdHd a,Tbl_PoSupplierHd b  Where a.PoNo=b.PoNo and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' ";
                                }
                                else if (txtOption.Text != "" && txtBased.Text == "")
                                {
                                    StrSql = "select distinct b.PoNo,b.PoDate,a.PoAmdNo,a.PoAmdDate from Tbl_POSupplierAmdHd a,Tbl_PoSupplierHd b  Where a.PoNo=b.PoNo and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && txtBased.Text != "")
                                {
                                    StrSql = "select distinct b.PoNo,b.PoDate,a.PoAmdNo,a.PoAmdDate from Tbl_POSupplierAmdHd a,Tbl_PoSupplierHd b  Where a.PoNo=b.PoNo and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.SupCode='" + txtBased.Text + "' ";
                                }
                                else if (txtOption.Text == "" && txtBased.Text != "")
                                {
                                    StrSql = "select distinct b.PoNo,b.PoDate,a.PoAmdNo,a.PoAmdDate from Tbl_POSupplierAmdHd a,Tbl_PoSupplierHd b  Where a.PoNo=b.PoNo and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SupCode='" + txtBased.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "b.PoNo", "b.PoDate", this, "where", "PurchaseOrder No", "PurchaseOrder Date", "Desc", "a.PoAmdNo", "PurchaseOrderAmendment No", "a.PoAmdDate", "PurchaseOrderAmendment Date", "", "", "", "", "", "", "", 0, "");
                            }


                        }
                        //if (Convert.ToInt32(strOptBase) == 0)
                        //{
                        //    if (txtBased.Text != "")
                        //    {
                        //        StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PoAmdNo='" + txtBased.Text + "' and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "A.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                        //else if (Convert.ToInt32(strOptBase) == 1)
                        //{
                        //    if (txtOption.Text != "")
                        //    {
                        //        StrSql = "SELECT PoAmdNo,PoAmdDate,PoNo,PartyName FROM Tbl_POSupplierAmdHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode  and a.LocationCode='" + txtOption.Text + "' and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "SELECT PoAmdNo,PoAmdDate,PoNo,PartyName FROM Tbl_POSupplierAmdHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode   and a.PoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "PoAmdNo", "PoAmdDate", this, "where", "Purchase Order Amendment No", "Purchase Order Amendment Date", "Desc", "PoNo", "Purchase Order No", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}

                    }
                    else if (MdlAuto.StrReportVar == "ServicePORpt")
                    {
                        StrSql = "SELECT ServicePoNo,ServicePoDate,PartyCode,PartyName FROM Tbl_ServicePOHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode  and ServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "ServicePoNo", "ServicePoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "SupCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Sales

                    else if (MdlAuto.StrReportVar == "InvoiceStk")
                    {
                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerName from ViwVinvoice where  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "Where", "Invoice No", "Invoice Date", "Asc", "CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "Invoice")
                    {
                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerName from ViwVinvoice where  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "Where", "Invoice No", "Invoice Date", "Asc", "CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }


                    else if (MdlAuto.StrReportVar == "RptWorkOrder")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct WorkOrderNo,WorkOrderDate from Tbl_WorkOrderHt where CustomerCode='" + txtBased.Text + "' and WorkOrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "WorkOrderNo", "WorkOrderDate", this, "where", "WorkOrder No", "WorkOrder Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct WorkOrderNo,WorkOrderDate from Tbl_WorkOrderHt Where WorkOrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "WorkOrderNo", "WorkOrderDate", this, "where", "WorkOrder No", "WorkOrder Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct A.CustomerCode,CustomerName from Tbl_WorkOrderHt A,Tbl_CustomerHt B  where A.CustomerCode=B.CustomerCode And WorkOrderNo='" + txtOption.Text + "' and WorkOrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "A.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct A.CustomerCode,CustomerName from Tbl_WorkOrderHt A,Tbl_CustomerHt B Where A.CustomerCode=B.CustomerCode And WorkOrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "A.CustomerCode", "CustomerName", this, "Where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }
                    else if (MdlAuto.StrReportVar == "Rptinvoice")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct InvoiceNo,InvoiceDate from Tbl_InvoiceHt where ProjectCode='" + txtBased.Text + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct InvoiceNo,InvoiceDate from Tbl_InvoiceHt Where InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct A.ProjectCode,ProjectName from Tbl_InvoiceHt A,Tbl_ProjectMaster B  where A.ProjectCode=B.ProjectCode and InvoiceNo='" + txtOption.Text + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "A.ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct A.ProjectCode,ProjectName from Tbl_InvoiceHt A,Tbl_ProjectMaster B Where A.ProjectCode=B.ProjectCode and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "A.ProjectCode", "ProjectName", this, "Where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }
                    else if (MdlAuto.StrReportVar == "Rptsalesregister")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct CustomerCode,CustomerName from ViwSalesRegister where ProjectCode='" + txtBased.Text + "' and WorkOrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct CustomerCode,CustomerName from ViwSalesRegister Where WorkOrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct ProjectCode,ProjectName from ViwSalesRegister  where CustomerCode='" + txtOption.Text + "' and WorkOrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct ProjectCode,ProjectName from ViwInvoiceSumProj Where InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "ProjectCode", "ProjectName", this, "Where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }
                    else if (MdlAuto.StrReportVar == "RptsalesregisterCust")
                    {
                        StrSql = "select distinct CustomerCode,CustomerName from ViwSalesRegister Where WorkOrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "Where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Rptproductvssum")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                //StrSql = "select distinct A.SupCode,A.SupName From Tbl_POSupplierHd A,Tbl_POSupplierDt B where A.PoNo=B.PoNo and B.MatCode='" + txtBased.Text + "' and  A.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = "select distinct ProjectCode,ProjectName from viwprojectactualvsinvoice where InvoiceNo='" + txtBased.Text + "'  and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct ProjectCode,ProjectName from viwprojectactualvsinvoice where InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                //StrSql = "select distinct A.MatCode,A.MatName From Tbl_POSupplierDt A,Tbl_POSupplierHd B where A.PoNo=B.PoNo and B.SupCode='" + txtOption.Text + "' and  B.PoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                                StrSql = "select distinct InvoiceNo,InvoiceDate from viwprojectactualvsinvoice where ProjectCode='" + txtOption.Text + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct InvoiceNo,InvoiceDate from viwprojectactualvsinvoice where InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "InvoiceSummery")
                    {
                        StrSql = "select distinct ProjectCode,ProjectName from ViwInvSumm where InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptinvoiceVoucher")
                    {
                        StrSql = "select distinct InvoiceNo,InvoiceDate from Tbl_InvoiceHt where InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Time Sheet
                    else if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select TimeSheetNo,TimeSheetDate from Tbl_TimeSheetSummaryHt where TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select TimeSheetNo,TimeSheetDate from Tbl_TimeSheetSummaryHt where TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and CustomerCode='" + txtBased.Text + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select TimeSheetNo,TimeSheetDate from Tbl_TimeSheetSummaryHt where TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and CustomerCode='" + txtBased.Text + "'and ProjectCode='" + TxtBase2.Text + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select TimeSheetNo,TimeSheetDate from Tbl_TimeSheetSummaryHt where TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'and ProjectCode='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "TimeSheetNo", "TimeSheetDate", this, "where", "Time Sheet No", "Time Sheet Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select a.CustomerCode,CustomerName from Tbl_TimeSheetSummaryHt a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select a.CustomerCode,CustomerName from Tbl_TimeSheetSummaryHt a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'and TimeSheetNo='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select a.CustomerCode,CustomerName from Tbl_TimeSheetSummaryHt a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'and TimeSheetNo='" + txtOption.Text + "'and ProjectCode='" + TxtBase2.Text + "' ";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select a.CustomerCode,CustomerName from Tbl_TimeSheetSummaryHt a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'and ProjectCode='" + TxtBase2.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select a.ProjectCode,ProjectName from Tbl_TimeSheetSummaryHt a,Tbl_ProjectMaster b where a.ProjectCode=b.ProjectCode and TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' ";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "select a.ProjectCode,ProjectName from Tbl_TimeSheetSummaryHt a,Tbl_ProjectMaster b where a.ProjectCode=b.ProjectCode and TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'and TimeSheetNo='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "select a.ProjectCode,ProjectName from Tbl_TimeSheetSummaryHt a,Tbl_ProjectMaster b where a.ProjectCode=b.ProjectCode and TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'and TimeSheetNo='" + txtOption.Text + "'and a.CustomerCode='" + txtBased.Text + "' ";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "select a.ProjectCode,ProjectName from Tbl_TimeSheetSummaryHt a,Tbl_ProjectMaster b where a.ProjectCode=b.ProjectCode and TimeSheetDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'and a.CustomerCode='" + txtBased.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                    else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct A.EmployeeCode,EmployeeName from ViwEmployeeWorkedDet A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode And MainProject='" + txtBased.Text + "'  and WorkedDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct A.EmployeeCode,EmployeeName from ViwEmployeeWorkedDet A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode And WorkedDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "A.EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct A.MainProject,ProjectName from ViwEmployeeWorkedDet A,ViwProjectMaster B where A.MainProject=B.ProjectCode And EmployeeCode='" + txtOption.Text + "' and WorkedDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct A.MainProject,ProjectName from ViwEmployeeWorkedDet A,ViwProjectMaster B where A.MainProject=B.ProjectCode And WorkedDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "A.MainProject", "ProjectName", this, "where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "RptMISTimeSheet")
                    {
                        StrSql = "select distinct MainProject,ProjectName from ViwEmployeeWorkedDet A,ViwProjectMaster B where A.MainProject=B.ProjectCode and WorkedDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "MainProject", "ProjectName", this, "where", "Project Code", "Project Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Stores
                    else if (MdlAuto.StrReportVar == "SupplierGRN")
                    {
                        StrSql = "SELECT GrnNo,GrnDate,SupplierCode,SupplierName FROM Tbl_SupGrnHd A where GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "GrnNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "SuppGRNSummary")
                    {
                        StrSql = "SELECT GrnNo,GrnDate,SupplierCode,SupplierName FROM Tbl_SupGrnHd A where GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "GrnNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Quality
                    else if (MdlAuto.StrReportVar == "Inspection")
                    {
                        StrSql = "SELECT distinct InspNo,InspDt,PartyName FROM TBL_SUPPINSPHD A,Tbl_VendorHd B where A.SuppCode=B.PartyCode and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "PartyName", "Party Name", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "PredisInspection")
                    {
                        StrSql = " select distinct a.InvoiceNo,a.InvoiceDate,a.CustomerName,b.ItemName from Tbl_PredisInspHd a ,Tbl_ItemHd b,Tbl_PredisFinalInspDetails c where a.PartCode=b.ItemCode and  a.EntryNo=c.EntryNo and  a.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "a.InvoiceNo", "a.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "a.CustomerName", "Customer Name", "b.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "SuppInspPnd")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode ,b.LocationName  from VIWSUPPGRNPND a, Tbl_Location b where a.LocationCode=b.LocationCode and a.SupplierCode ='" + txtBased.Text + "' and  GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode ,b.LocationName  from VIWSUPPGRNPND a, Tbl_Location b where a.LocationCode=b.LocationCode and  GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct SupplierCode,SupplierName  from VIWSUPPGRNPND where LocationCode ='" + txtOption.Text + "' and  GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct SupplierCode,SupplierName  from VIWSUPPGRNPND where  GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                }
                    #endregion

                else  
                    
                /// Pirticular Based  -----------------------------------------------------------
                //--------------------------------------------------------------------------------------
                {
                    #region Accounts Master
                    if (MdlAuto.StrReportVar == "RptGroup")
                    {
                        StrSql = "select distinct Code,SchCategory from Tbl_MainGroupHeader";
                        SW.SWComSearch(StrSql, "", "Code", "SchCategory", this, "", "Group Header Code", "Schedule Category", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }                 
                    else if (MdlAuto.StrReportVar == "RptAccount")
                    {
                        StrSql = "select distinct AccCode,AccName from Tbl_Account";
                        SW.SWComSearch(StrSql, "", "AccCode", "AccName", this, "", "Account Code", "Account Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptSubGroup")
                    {
                        StrSql = "select distinct AccHead,grpcode from Tbl_SubGroup";
                        SW.SWComSearch(StrSql, "", "AccHead", "grpcode", this, "", "Group Header Name", "Sub Group Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptMaster")
                    {
                        StrSql = "select distinct AccCode,AccName from Tbl_Account";
                        SW.SWComSearch(StrSql, "", "AccCode", "AccName", this, "", "Account Code", "Account Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptOpenBls")
                    {
                        StrSql = "select distinct AccCode,AccName from Tbl_Account";
                        SW.SWComSearch(StrSql, "", "AccCode", "AccName", this, "", "Account Code", "Account Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Account Transaction  
                    else if (MdlAuto.StrReportVar == "RptCustRecpt")
                    {
                        StrSql = "select distinct ReceiptNo,ReceiptDate,CustomerCode,CustomerName from Tbl_CustomerReceiptHd where AccYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "ReceiptNo", "ReceiptDate", this, "where", "Receipt No", "Receipt Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptDeletedVoucher")
                    {
                        if (ChkDeletedVoucher.Checked == true)
                        {
                            StrSql = "select distinct Flag from ViwDeletedVoucher";
                            SW.SWComSearch(StrSql, "", "Flag", "", this, "", "Voucher Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (ChkCanceledVoucher.Checked == true)
                        {
                            StrSql = "select distinct Flag from ViwCanceledVoucher";
                            SW.SWComSearch(StrSql, "", "Flag", "", this, "where", "Voucher Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (ChkEditedVoucher.Checked == true)
                        {
                            StrSql = "select distinct Flag from ViwEditedVoucher";
                            SW.SWComSearch(StrSql, "", "Flag", "", this, "where", "Voucher Type", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "RptPurBill")
                    {
                        StrSql = "select distinct VoucherNo,VoucherDate,PartyCode,PartyName from Tbl_PurchaseBillHd where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "PartyCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "RptSupplierPayment")
                    {
                        StrSql = "select distinct EntryNo,EntryDt,SupplierCode,SupplierName from Tbl_SupplierPaymentAdviseHd";
                        SW.SWComSearch(StrSql, "", "EntryNo", "EntryDt", this, "", "Entry No", "Entry Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "RptSuppPay")
                    {
                        StrSql = "select distinct PaymentNo,PaymentDate,SupplierCode,SupplierName from Tbl_SupplierPaymentHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "PaymentNo", "PaymentDate", this, "where", "Payment No", "Payment Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptCashRecept")
                    {
                        StrSql = "select distinct VocherNo,VocherDate,ReceivedByCode,ReceivedByName from Tbl_CashReceiptHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VocherNo", "VocherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "ReceivedByCode", "ReceivedBy Code", "ReceivedByName", "ReceivedBy Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptCashPay")
                    {
                        StrSql = "select distinct VocherNo,VocherDate,PaidByCode,PaidByName from Tbl_CashPaymentHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VocherNo", "VocherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "PaidByCode", "PaidBy Code", "PaidByName", "PaidBy Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptBankRecpt")
                    {
                        StrSql = "select distinct VoucherNo,VoucherDate,DepositedCode,DepositedName from Tbl_BankReceiptHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "DepositedCode", "Deposited Code", "DepositedName", "Deposited Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptBankPay")
                    {
                        StrSql = "select distinct VoucherNo,VoucherDate,PaidByCode,PaidByName from Tbl_BankPaymentHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "PaidByCode", "PaidBy Code", "PaidByName", "PaidBy Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptCredit")
                    {
                        StrSql = "select distinct CreditNoteNo,CreditNoteDate,CustomerCode,CustomerName from Tbl_CreditNoteHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "CreditNoteNo", "CreditNoteDate", this, "where", "Voucher No", "Voucher Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptDebit")
                    {
                        StrSql = "select distinct DebitNoteNo,DebitNoteDate,SupplierCode,SupplierName from Tbl_DebitNoteHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "DebitNoteNo", "DebitNoteDate", this, "where", "Debit Note No", "Debit Note Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptContra")
                    {
                        StrSql = "select distinct VoucherNo,VoucherDate from Tbl_ContraEntry where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptJournal")
                    {
                        StrSql = "select distinct VocherNo,VocherDate from Tbl_JournalHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VocherNo", "VocherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptSystemJV")
                    {
                        StrSql = "select distinct VoucherNo,VoucherDate from Tbl_SystemJV where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptReconClear")
                    {
                        StrSql = "select distinct A.AccountCode,A.AccountName from Tbl_ReconciliationHd A, Tbl_ReconciliationDt B Where A.SlNo=B.SlNo and B.ClearDate<>'' or B.ClearDate is not null ";
                        SW.SWComSearch(StrSql, "", "A.AccountCode", "A.AccountName", this, "Where", "Account Code", "Accoount Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptReconNotClear")
                    {
                        StrSql = "select distinct A.BankName,B.AccName from ViwQAcReconBal A, Tbl_CashBank B Where A.BankName=B.AccCode and B.Account='Bank A/C'";
                        SW.SWComSearch(StrSql, "", "A.BankName", "B.AccName", this, "where", "Bank Code", "Bank Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptSuppayable")
                    {
                        StrSql = "select distinct PartyCode,PartyName from Tbl_PurchaseBillHd";
                        SW.SWComSearch(StrSql, "", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptOutPayments")
                    {
                        StrSql = "select distinct PartyCode,PartyName from ViwOutPayments ";
                        SW.SWComSearch(StrSql, "", "PartyCode", "PartyName", this, "", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptOutReceipts")
                    {
                        StrSql = "select distinct CustomerCode,CustomerName from ViwOutReceipts";
                        SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptOutReceiptsDay")
                    {
                        StrSql = "select distinct CustomerCode,CustomerName from ViwOutReceipts";
                        SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptOutPaymentsDay")
                    {
                        StrSql = "select distinct PartyCode,PartyName from ViwOutPayments ";
                        SW.SWComSearch(StrSql, "", "PartyCode", "PartyName", this, "", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CSTpurchase")
                    {
                        StrSql = "SELECT BillNo,BillDate,PurchaseOrderNo,PurchaseOrderDate,PartyName FROM ViwPurchaseBill Where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "BillNo", "BillDate", this, "where", "Bill No", "Bill Date", "Desc", "PurchaseOrderNo", "Purchase Order No", "PurchaseOrderDate", "Purchase Order Date", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptTDSPayment")
                    {
                        StrSql = "SELECT VoucherNo,VoucherDate,TDSType FROM Tbl_TDSPaymentVoucherHd Where AccYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "TDSType", "TDS Type", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptVatArrival")
                    {
                        StrSql = "SELECT VatNo,VatDate FROM Tbl_VatArrivalHd Where AccYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VatNo", "VatDate", this, "where", "VAT No", "VAT Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "ServiseTaxPay")
                    {
                        StrSql = "select distinct SiNo,SiDate,FromDate,ToDate from Tbl_ServiceTaxPayment";
                        SW.SWComSearch(StrSql, "", "SiNo", "SiDate", this, "", "SINO", "SI Date", "Desc", "FromDate", "From Date", "ToDate", "To Date", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "RptRegister")
                    {
                        StrSql = "select distinct PartyCode,PartyName from Tbl_PurchaseBillHd  where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "PartyCode", "PartyName", this, "where", "Party Code", "Paty Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "BankInsCalc")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select SINo,SIDt from Tbl_InterestCalcHt where AccNo='" + txtBased.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select SINo,SIDt From Tbl_InterestCalcHt where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SINo", "SIDt", this, "where", "SI No", "SI Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct AccNo,AccName From Tbl_InterestCalcHt where SINo='" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct AccNo,AccName From Tbl_InterestCalcHt where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "AccNo", "AccName", this, "where", "Bank Account No", "Bank Account Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "RptFinal")
                    {
                        StrSql = "select distinct FinalSettlementNo,FinalSettlementDate,EmployeeCode from Tbl_FinalSettlementHt  where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "FinalSettlementNo", "FinalSettlementDate", this, "where", "Final SettlementNo", "FinalSettlement Date", "Desc", "EmployeeCode", "Employee Code", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Payroll


                    else if (MdlAuto.StrReportVar == "RptEsic")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct b.DepartmentCode,a.DepartmentName from Tbl_DepartmentMaster a ,viwEsiReport b left outer join  Tbl_EmployeeMaster c on b.EmployeeCode=c.EmployeeCode where a.DepartmentCode=c.DepartmentCode and b.EmployeeCode='" + txtBased.Text + "' and PMonth='" + CmbMonth.Text + "' and PYear ='" + TxtYear.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct b.DepartmentCode,a.DepartmentName from Tbl_DepartmentMaster a,viwEsiReport b where a.DepartmentCode=b.DepartmentCode and PMonth='" + CmbMonth.Text + "' and PYear ='" + TxtYear.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "b.DepartmentCode", "a.DepartmentName", this, "where", "Department Code", "Department Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.EmployeeCode,b.EmployeeName from viwEsiReport a left outer join  Tbl_EmployeeMaster b on a.EmployeeCode=b.EmployeeCode,Tbl_DepartmentMaster c where b.DepartmentCode ='"+txtOption.Text+"' and PMonth='" + CmbMonth.Text + "' and PYear ='" + TxtYear.Text + "'";
                                SW.SWComSearch(StrSql, "", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct EmployeeCode,EmployeeName from viwEsiReport where PMonth='" + CmbMonth.Text + "' and PYear ='" + TxtYear.Text + "'";
                                SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }

                    //else if (MdlAuto.StrReportVar == "RptEsic")
                    //{
                    //    if (txtBased.Text != "")
                    //    {
                    //        StrSql = "select distinct EmployeeCode,EmployeeName from viwEsiReport where PMonth='" + CmbMonth.Text + "' and PYear ='" + TxtYear.Text + "'";
                    //        //StrSql = "select distinct EmployeeCode,EmployeeName from viwEsiReport";
                    //        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    return;
                    //}

                    else if (MdlAuto.StrReportVar == "RptCSV")
                    {
                        StrSql = "Select distinct a.DepartmentCode,b.DepartmentName  from Tbl_SalaryProcess a,Tbl_DepartmentMaster b  where a.DepartmentCode=b.DepartmentCode and PMonth='" + CmbMonth.Text + "' and PYear ='" + TxtYear.Text + "'";
                        //StrSql = "Select distinct a.EmployeeCode,b.EmployeeName  from Tbl_SalaryProcess a,Tbl_EmployeeMaster b  where a.EmployeeCode=b.EmployeeCode";
                        SW.SWComSearch(StrSql, "", "a.DepartmentCode", "b.DepartmentName", this, "where", "a.Department Code", "b.Department Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "RptEmployee")
                    {
                        StrSql = "select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptLessthen8Hrs")
                    {
                        StrSql = "select distinct EmployeeCode,EmployeeName from ViwAttendanceLessThen0730";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "LoanSummary")
                    {
                        String Where = "Where";
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select A.EmployeeCode,EmployeeName from Tbl_LoanSplitUp A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode and LoanRequestNo='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct A.EmployeeCode,EmployeeName From Tbl_LoanSplitUp A,Tbl_EmployeeMaster B where  A.EmployeeCode=B.EmployeeCode";
                            }
                            SW.SWComSearch(StrSql, "", "A.EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct LoanRequestNo,LoanRequestDate From Tbl_LoanSplitUp where EmployeeCode='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct LoanRequestNo,LoanRequestDate From Tbl_LoanSplitUp";
                                Where = "";
                            }
                            SW.SWComSearch(StrSql, "", "LoanRequestNo", "LoanRequestDate", this, "" + Where + "", "Loan Request No", "Loan Request Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "LeaveCalender")
                    {
                        StrSql = "select distinct LeaveCalanderYear from Tbl_LeaveCalender";
                        SW.SWComSearch(StrSql, "", "LeaveCalanderYear", "", this, "Leave Calander Year", "", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "NonWorkingSaturday")
                    {
                        StrSql = "select distinct CalanderYear from Tbl_NonWorkingSaturday";
                        SW.SWComSearch(StrSql, "", "CalanderYear", "", this, "Calander Year", "", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "LeaveStatus")
                    {
                        StrSql = "select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "PayElementMapping")
                    {
                        StrSql = "select a.EmployeeCode,b.EmployeeName from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode";
                        SW.SWComSearch(StrSql, "", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "LeaveRequest")
                    {
                        StrSql = "select LeaveRequestNo,LeaveRequestDate from Tbl_LeaveRequest where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "LeaveRequestNo", "LeaveRequestDate", this, "where", "Leave Request No", "Leave Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "LoanRequest")
                    {
                        StrSql = "select LoanRequestNo,LoanRequestDate from Tbl_LoanRequest where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "LoanRequestNo", "LoanRequestDate", this, "where", "Loan Request No", "Loan Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "ResignationForm")
                    {
                        StrSql = "select ResignationNo,ResignationDate from Tbl_ResignationApproval where FinalFlag=1 and AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "ResignationNo", "ResignationDate", this, "where", "Resignation No", "Resignation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "LoanSplitUp")
                    {
                        StrSql = "select a.EmployeeCode,EmployeeName from Tbl_LoanSplitUp a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode";
                        SW.SWComSearch(StrSql, "", "a.EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "AttendanceEntry")
                    {
                        StrSql = "select a.EmployeeCode,EmployeeName  from Tbl_AttandanceEntry a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CompensationSchedule")
                    {
                        StrSql = "select distinct a.EmployeeCode,EmployeeName from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode";
                        SW.SWComSearch(StrSql, "", "a.EmployeeCode", "EmployeeName", this, "Where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptEmployeeAttendanceDet")
                    {
                        StrSql = "select distinct EmployeeCode,EmployeeName from Tbl_Attendance where Left(DateName(MM,AttendanceDate),3)='" + CmbMonth.Text + "' and Year(AttendanceDate)='" + TxtYear.Text + "'";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "LeaveRegister")
                    {
                        StrSql = "select distinct EmployeeCode,EmployeeName from Tbl_TempLeaveRegister";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "PermissionRegister")
                    {
                        StrSql = "select distinct EmployeeCode,EmployeeName from ViwPermissionRegister";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "EPF")
                    {
                        if (CmbMonth.Text != "" && TxtYear.Text != "")
                        {
                            StrSql = "select distinct EmployeeCode,EmployeeName,PYear from ViwEPFparticular  ";
                            SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "", "EmployeeCode", "EmployeeName", "Desc", "PYear", "Year", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "SalaryTransferBank")
                    {
                        if (CmbMonth.Text != "" && TxtYear.Text != "")
                        {
                            StrSql = "select distinct BankName from Tbl_SalaryProcess A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.PMonth='" + CmbMonth.Text + "' and A.PYear='" + TxtYear.Text + "' and BankName<>''";
                            SW.SWComSearch(StrSql, "", "BankName", "", this, "where", "Ban kName", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "ProfesstionalTax")
                    {
                        if (CmbMonth.Text != "" && TxtYear.Text != "")
                        {
                            StrSql = "select distinct A.EmployeeCode,B.EmployeeName from Tbl_SalaryProcess A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.PMonth='" + CmbMonth.Text + "' and A.PYear='" + TxtYear.Text + "'";
                            SW.SWComSearch(StrSql, "", "A.EmployeeCode", "B.EmployeeName", this, "where", "EmployeeCode", "EmployeeName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "LoanDetails")
                    {
                        StrSql = "select A.EmployeeCode,EmployeeName from Tbl_LoanRequestApproval A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode and FinalFlag=1";
                        SW.SWComSearch(StrSql, "", "A.EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Form19")
                    {
                        StrSql = "select EmployeeCode,EmployeeName from Tbl_EmployeeMaster Where DateOfResign is Not Null";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Form10C")
                    {
                        StrSql = "select EmployeeCode,EmployeeName from Tbl_EmployeeMaster Where DateOfResign is Not Null";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Form13")
                    {
                        StrSql = "select EmployeeCode,EmployeeName from Tbl_EmployeeMaster";
                        SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Purchase


                    else if (MdlAuto.StrReportVar == "Itemstock")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode ,b.LocationName  from viwItemStkRpt a, Tbl_Location b where a.LocationCode=b.LocationCode and a.ItemCode ='"+txtBased.Text +"'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode ,b.LocationName  from viwItemStkRpt a, Tbl_Location b where a.LocationCode=b.LocationCode";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if(Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.ItemCode,b.ItemName  from viwItemStkRpt a, Tbl_ItemHd  b where a.ItemCode =b.ItemCode and a.LocationCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.Itemcode,b.ItemName  from viwItemStkRpt a, Tbl_ItemHd b where  a.ItemCode =b.ItemCode";
                            }
                            SW.SWComSearch(StrSql, "", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "IssueStock")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode ,b.LocationName  from Tbl_ItemIssueStock a, Tbl_Location b where a.LocationCode=b.LocationCode and a.ItemCode ='" + txtBased.Text + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode ,b.LocationName  from Tbl_ItemIssueStock a, Tbl_Location b where a.LocationCode=b.LocationCode";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.ItemCode,b.ItemName  from Tbl_ItemIssueStock a, Tbl_ItemHd  b where a.ItemCode =b.ItemCode and a.LocationCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.Itemcode,b.ItemName  from Tbl_ItemIssueStock a, Tbl_ItemHd b where  a.ItemCode =b.ItemCode";
                            }
                            SW.SWComSearch(StrSql, "", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "SupplierSch")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.SupplierCode,b.PartyName from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode ";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.SupplierCode,b.PartyName from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and A.AccountYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleMonth='" + txtBased.Text + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.SupplierCode,b.PartyName from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and A.AccountYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleMonth='" + txtBased.Text + "' and a.ScheduleNo='" + TxtBase2.Text + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.SupplierCode,b.PartyName from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and A.AccountYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleNo='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.SupplierCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct ScheduleMonth from Tbl_SupplierScheduleHd where AccountYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct ScheduleMonth from Tbl_SupplierScheduleHd where AccountYear ='" + MdlAuto.StrAccYear + "' and SupplierCode='" + txtOption.Text + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct ScheduleMonth from Tbl_SupplierScheduleHd where AccountYear ='" + MdlAuto.StrAccYear + "' and SupplierCode='" + txtOption.Text + "' and ScheduleNo='" + TxtBase2.Text + "'";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct ScheduleMonth from Tbl_SupplierScheduleHd where AccountYear ='" + MdlAuto.StrAccYear + "' and ScheduleNo='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ScheduleMonth", "", this, "where", "Schedule Month", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct a.ScheduleNo,a.ScheduleDate from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and  a.AccountYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct a.ScheduleNo,a.ScheduleDate from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and a.AccountYear ='" + MdlAuto.StrAccYear + "' and a.SupplierCode='" + txtOption.Text + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "select distinct a.ScheduleNo,a.ScheduleDate from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and a.AccountYear ='" + MdlAuto.StrAccYear + "' and a.SupplierCode='" + txtOption.Text + "' and a.ScheduleMonth='" + txtBased.Text + "'";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "select distinct a.ScheduleNo,a.ScheduleDate from Tbl_SupplierScheduleHd a, Tbl_VendorHd b where a.SupplierCode=b.PartyCode and a.AccountYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleMonth='" + txtBased.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }

                    else if (MdlAuto.StrReportVar == "SupplierSchAmd")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.SuppCode,b.PartyName from Tbl_SupSchAmdHd a, Tbl_VendorHd b where a.SuppCode=b.PartyCode and a.SchAmdNo ='" + txtBased.Text + "'";
                                SW.SWComSearch(StrSql, "", "a.SuppCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select  distinct a.SuppCode,b.PartyName from Tbl_SupSchAmdHd a, Tbl_VendorHd b where a.SuppCode=b.PartyCode";
                                SW.SWComSearch(StrSql, "", "a.SuppCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.SchAmdNo,a.SchAmdDt from Tbl_SupSchAmdHd a, Tbl_VendorHd b where a.SuppCode=b.PartyCode and a.SuppCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.SchAmdNo,a.SchAmdDt from Tbl_SupSchAmdHd a, Tbl_VendorHd b where a.SuppCode=b.PartyCode ";
                            }
                            SW.SWComSearch(StrSql, "", "a.SchAmdNo", "a.SchAmdDt", this, "where", "Schedule No", "Schedule Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "SubConSch")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode  and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode  and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.SchMonth='" + txtBased.Text + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode  and a.AccYear ='" + MdlAuto.StrAccYear + "'  and a.SchMonth='" + txtBased.Text + "' and a.ScheduleNo='" + TxtBase2.Text + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode  and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleNo='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.SubContractCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct SchMonth from Tbl_SubConPoSchHd where AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct SchMonth from Tbl_SubConPoSchHd where AccYear ='" + MdlAuto.StrAccYear + "' and SubContractCode='" + txtOption.Text + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct SchMonth from Tbl_SubConPoSchHd where AccYear ='" + MdlAuto.StrAccYear + "'  and SubContractCode='" + txtOption.Text + "' and ScheduleNo='" + TxtBase2.Text + "'";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct SchMonth from Tbl_SubConPoSchHd where AccYear ='" + MdlAuto.StrAccYear + "' and ScheduleNo='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SchMonth", "", this, "where", "Schedule Month", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select  distinct a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "select  distinct a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.SubContractCode='" + txtOption.Text + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "select  distinct a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo and a.AccYear ='" + MdlAuto.StrAccYear + "'  and a.SubContractCode='" + txtOption.Text + "' and a.SchMonth='" + txtBased.Text + "'";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "select  distinct a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.SchMonth='" + txtBased.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }

                    else if (MdlAuto.StrReportVar == "SubConSchAmd")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct LocationCode,LocationName from ViwSubConCrystal  where AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct LocationCode,LocationName from ViwSubConCrystal  where AccYear ='" + MdlAuto.StrAccYear + "' and SubContractCode='" + txtBased.Text + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct LocationCode,LocationName from ViwSubConCrystal  where AccYear ='" + MdlAuto.StrAccYear + "' and SubContractCode='" + txtBased.Text + "' and SubConPoSchAmdNo='" + TxtBase2.Text + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct LocationCode,LocationName from ViwSubConCrystal  where AccYear ='" + MdlAuto.StrAccYear + "'  and SubConPoSchAmdNo='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct SubContractCode,SubContractName from ViwSubConCrystal where AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct SubContractCode,SubContractName from ViwSubConCrystal where AccYear ='" + MdlAuto.StrAccYear + "' and LocationCode='" + txtOption.Text + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct SubContractCode,SubContractName from ViwSubConCrystal where AccYear ='" + MdlAuto.StrAccYear + "'  and LocationCode='" + txtOption.Text + "' and SubConPoSchAmdNo='" + TxtBase2.Text + "'";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct SubContractCode,SubContractName from ViwSubConCrystal where AccYear ='" + MdlAuto.StrAccYear + "' and SubConPoSchAmdNo='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SubContractCode", "SubContractName", this, "where", "Party code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct SubConPoSchAmdNo,SubConPoSchAmdDate from ViwSubConCrystal where AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct SubConPoSchAmdNo,SubConPoSchAmdDate from ViwSubConCrystal where AccYear ='" + MdlAuto.StrAccYear + "' and LocationCode='" + txtOption.Text + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "select distinct SubConPoSchAmdNo,SubConPoSchAmdDate from ViwSubConCrystal where AccYear ='" + MdlAuto.StrAccYear + "'  and LocationCode='" + txtOption.Text + "' and SubContractCode='" + txtBased.Text + "'";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "select distinct SubConPoSchAmdNo,SubConPoSchAmdDate from ViwSubConCrystal where AccYear ='" + MdlAuto.StrAccYear + "' and SubContractCode='" + txtBased.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SubConPoSchAmdNo", "SubConPoSchAmdDate", this, "where", "ScheduleAmd No", "ScheduleAmd Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }


                    else if (MdlAuto.StrReportVar == "FGList")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct  a.LocationCode,b.LocationName  from ViwFgList a,Tbl_Location b  where a.LocationCode=b.LocationCode and a.ItemCode='" + txtBased.Text + "' ";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName  from ViwFgList a,Tbl_Location b  where a.LocationCode=b.LocationCode";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }

                        }
                        else
                        {

                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct  a.ItemCode,b.ItemName  from ViwFgList a,ViwItem b  where a.ItemCode=b.ItemCode and a.LocationCode='" + txtOption.Text + "' ";
                                SW.SWComSearch(StrSql, "", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.ItemCode,b.ItemName  from ViwFgList a,ViwItem b  where a.ItemCode=b.ItemCode";
                                SW.SWComSearch(StrSql, "", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }


                        }

                    }
                    
                    else if (MdlAuto.StrReportVar == "VendorMaster")
                    {
                        StrSql = "select PartyCode,PartyName from Tbl_VendorHt";
                        SW.SWComSearch(StrSql, "", "PartyCode", "PartyName", this, "", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "MDAREPORT")
                    {
                        StrSql = "select EntryNo,EntryDate from Tbl_MatdisAdviceHd";
                        SW.SWComSearch(StrSql, "", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "ServicePORpt")
                    {
                        StrSql = "SELECT ServicePoNo,ServicePoDate,PartyCode,PartyName FROM Tbl_ServicePOHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "ServicePoNo", "ServicePoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "SupCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "ItemMaster")
                    {
                        StrSql = "select ItemCode,ItemName,Specification from Tbl_ItemMaster";
                        SW.SWComSearch(StrSql, "", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Desc", "Specification", "Specification", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "BomRpt")
                    {
                        StrSql = "select  distinct a.PartCode,b.ItemName  from Tbl_BOMHd a, Tbl_ItemHd b where a.PartCode=b.ItemCode";
                        SW.SWComSearch(StrSql, "", "a.PartCode", "b.ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SupplierPO")
                    {
                        String Approvepo = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");

                        if (Approvepo == "Yes")
                        {
                            if (Convert.ToInt32(strOptBase) == 0)
                            {
                                if (txtBased.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.SupCode ='" + txtBased.Text + "'";
                                }
                                else if (txtBased.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.PoNo ='" + txtBased.Text + "'";
                                }
                                else if (txtBased.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.SupCode ='" + txtBased.Text + "' and  a.PoNo ='" + TxtBase2.Text + "'";
                                }
                                else if (txtBased.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 1)
                            {
                                if (txtOption.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' and a.PoNo='" + TxtBase2.Text + "' ";
                                }
                                else if (txtOption.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.PoNo='" + TxtBase2.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 2)
                            {
                                if (txtOption.Text == "" && txtBased.Text == "")
                                {
                                    StrSql = "SELECT distinct a.PoNo,a.PoDate FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where  a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                else if (txtOption.Text != "" && txtBased.Text == "")
                                {
                                    StrSql = "SELECT distinct a.PoNo,a.PoDate FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && txtBased.Text != "")
                                {
                                    StrSql = "SELECT distinct a.PoNo,a.PoDate FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and a.SupCode='" + txtBased.Text + "' ";
                                }
                                else if (txtOption.Text == "" && txtBased.Text != "")
                                {
                                    StrSql = "SELECT distinct a.PoNo,a.PoDate FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and  A.Accyear ='" + MdlAuto.StrAccYear + "'  and a.SupCode='" + txtBased.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "a.PoNo", "a.PoDate", this, "where", "Po No", "Po Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            if (Convert.ToInt32(strOptBase) == 0)
                            {
                                if (txtBased.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.SupCode ='" + txtBased.Text + "'";
                                }
                                else if (txtBased.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where   a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.PoNo ='" + txtBased.Text + "'";
                                }
                                else if (txtBased.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.SupCode ='" + txtBased.Text + "' and  a.PoNo ='" + TxtBase2.Text + "'";
                                }
                                else if (txtBased.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 1)
                            {
                                if (txtOption.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' and a.PoNo='" + TxtBase2.Text + "' ";
                                }
                                else if (txtOption.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "' and a.PoNo='" + TxtBase2.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 2)
                            {
                                if (txtOption.Text == "" && txtBased.Text == "")
                                {
                                    StrSql = "SELECT distinct a.PoNo,a.PoDate FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                else if (txtOption.Text != "" && txtBased.Text == "")
                                {
                                    StrSql = "SELECT distinct a.PoNo,a.PoDate FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && txtBased.Text != "")
                                {
                                    StrSql = "SELECT distinct a.PoNo,a.PoDate FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and a.SupCode='" + txtBased.Text + "' ";
                                }
                                else if (txtOption.Text == "" && txtBased.Text != "")
                                {
                                    StrSql = "SELECT distinct a.PoNo,a.PoDate FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "'  and a.SupCode='" + txtBased.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "a.PoNo", "a.PoDate", this, "where", "Po No", "Po Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }

                    }
                    //else if (MdlAuto.StrReportVar == "SupplierSch")
                    //{
                    //    StrSql = "select a.ScheduleNo,a.ScheduleDate from Tbl_Posupschedule a,Tbl_POSupplierHd b where a.PoNo=b.PoNo and b.Accyear ='" + MdlAuto.StrAccYear + "'";
                    //    SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}
                    else if (MdlAuto.StrReportVar == "SupplierSch")
                    {
                        //StrSql = "select a.ScheduleNo,a.ScheduleDate from Tbl_Posupschedule a,Tbl_POSupplierHd b where a.PoNo=b.PoNo and b.Accyear ='" + MdlAuto.StrAccYear + "'";
                        //SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        StrSql = "select a.ScheduleNo,a.ScheduleDate from Tbl_Posupschedule a,Tbl_POSupplierHd b,Tbl_SupplierScheduleHd c where a.PoNo=b.PoNo  and a.ScheduleNo=c.ScheduleNo and c.AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CashExpenseNO")
                    {
                        StrSql = "SELECT distinct a.CashExpNo,a.CashExpDate FROM Tbl_CashExpenseHd A inner join  Tbl_CashExpenseDt b  on a.CashExpNo=b.CashExpNo "; ;
                        SW.SWComSearch(StrSql, "", "a.CashExpNo", "a.CashExpDate", this, "where", "Cash Expenses No", "Cash Expenses Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SubConSch")
                    {
                        StrSql = "select a.ScheduleNo,a.ScheduleDate from  Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo and b.Accyr ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SupplierPOAmendment")
                    {
                        String Approvepo = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");

                        if (Approvepo == "Yes")
                        {
                            if (Convert.ToInt32(strOptBase) == 0)
                            {
                                if (txtBased.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.SupCode ='" + txtBased.Text + "'";
                                }
                                else if (txtBased.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.PoAmdNo ='" + txtBased.Text + "'";
                                }
                                else if (txtBased.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.SupCode ='" + txtBased.Text + "' and  a.PoAmdNo ='" + TxtBase2.Text + "'";
                                }
                                else if (txtBased.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 1)
                            {
                                if (txtOption.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierAmdHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierAmdHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierAmdHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' and a.PoAmdNo='" + TxtBase2.Text + "' ";
                                }
                                else if (txtOption.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.PoAmdNo='" + TxtBase2.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 2)
                            {
                                if (txtOption.Text == "" && txtBased.Text == "")
                                {
                                    StrSql = "SELECT distinct c.PoNo,c.PoDate,a.PoAmdNo,a.PoAmdDate FROM Tbl_POSupplierHd C inner Join Tbl_POSupplierAmdHd A On c.PoNo=a.PoNo  left join Tbl_VendorHd B on A.SupCode=B.PartyCode where  a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                else if (txtOption.Text != "" && txtBased.Text == "")
                                {
                                    StrSql = "SELECT distinct c.PoNo,c.PoDate,a.PoAmdNo,a.PoAmdDate FROM Tbl_POSupplierHd C inner Join Tbl_POSupplierAmdHd A On c.PoNo=a.PoNo  left join Tbl_VendorHd B on A.SupCode=B.PartyCode where  a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && txtBased.Text != "")
                                {
                                    StrSql = "SELECT distinct c.PoNo,c.PoDate,a.PoAmdNo,a.PoAmdDate FROM Tbl_POSupplierHd C inner Join Tbl_POSupplierAmdHd A On c.PoNo=a.PoNo  left join Tbl_VendorHd B on A.SupCode=B.PartyCode where  a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and a.SupCode='" + txtBased.Text + "' ";
                                }
                                else if (txtOption.Text == "" && txtBased.Text != "")
                                {
                                    StrSql = "SELECT distinct c.PoNo,c.PoDate,a.PoAmdNo,a.PoAmdDate FROM Tbl_POSupplierHd C inner Join Tbl_POSupplierAmdHd A On c.PoNo=a.PoNo  left join Tbl_VendorHd B on A.SupCode=B.PartyCode where  a.Status='Approved' and A.Accyear ='" + MdlAuto.StrAccYear + "'  and a.SupCode='" + txtBased.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "c.PoNo", "c.PoDate", this, "where", "Po No", "Po Date", "Desc", "a.PoAmdNo", "PoAmd No", "a.PoAmdDate", "PoAmd Date", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {

                            if (Convert.ToInt32(strOptBase) == 0)
                            {
                                if (txtBased.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.SupCode ='" + txtBased.Text + "'";
                                }
                                else if (txtBased.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.PoAmdNo ='" + txtBased.Text + "'";
                                }
                                else if (txtBased.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.SupCode ='" + txtBased.Text + "' and  a.PoAmdNo ='" + TxtBase2.Text + "'";
                                }
                                else if (txtBased.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 1)
                            {
                                if (txtOption.Text == "" && TxtBase2.Text == "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierAmdHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text == "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierAmdHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && TxtBase2.Text != "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierAmdHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' and a.PoAmdNo='" + TxtBase2.Text + "' ";
                                }
                                else if (txtOption.Text == "" && TxtBase2.Text != "")
                                {
                                    StrSql = "SELECT distinct a.SupCode,b.PartyName FROM Tbl_POSupplierHd A left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "' and a.PoAmdNo='" + TxtBase2.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (Convert.ToInt32(strOptBase) == 2)
                            {
                                if (txtOption.Text == "" && txtBased.Text == "")
                                {
                                    StrSql = "SELECT distinct c.PoNo,c.PoDate,a.PoAmdNo,a.PoAmdDate FROM Tbl_POSupplierHd C inner Join Tbl_POSupplierAmdHd A On c.PoNo=a.PoNo left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "'";
                                }
                                else if (txtOption.Text != "" && txtBased.Text == "")
                                {
                                    StrSql = "SELECT distinct c.PoNo,c.PoDate,a.PoAmdNo,a.PoAmdDate FROM  Tbl_POSupplierHd C inner Join Tbl_POSupplierAmdHd A On c.PoNo=a.PoNo left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                }
                                else if (txtOption.Text != "" && txtBased.Text != "")
                                {
                                    StrSql = "SELECT distinct c.PoNo,c.PoDate,a.PoAmdNo,a.PoAmdDate FROM  Tbl_POSupplierHd C inner Join Tbl_POSupplierAmdHd A On c.PoNo=a.PoNo left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and a.SupCode='" + txtBased.Text + "' ";
                                }
                                else if (txtOption.Text == "" && txtBased.Text != "")
                                {
                                    StrSql = "SELECT distinct c.PoNo,c.PoDate,a.PoAmdNo,a.PoAmdDate FROM  Tbl_POSupplierHd C inner Join Tbl_POSupplierAmdHd A On c.PoNo=a.PoNo left join Tbl_VendorHd B on A.SupCode=B.PartyCode where A.Accyear ='" + MdlAuto.StrAccYear + "'  and a.SupCode='" + txtBased.Text + "' ";
                                }
                                SW.SWComSearch(StrSql, "", "c.PoNo", "c.PoDate", this, "where", "Po No", "Po Date", "Desc", "a.PoAmdNo", "PoAmd No", "a.PoAmdDate", "PoAmd Date", "", "", "", "", "", "", "", 0, "");
                            }
                        }



                        //if (Convert.ToInt32(strOptBase) == 0)
                        //{
                        //    if (txtBased.Text != "")
                        //    {
                        //        StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.PoAmdNo ='" + txtBased.Text + "'";
                        //        SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //        return;
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_POSupplierAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                        //        SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //        return;
                        //    }
                        //}
                        //else if (Convert.ToInt32(strOptBase) == 1)
                        //{
                        //    if (txtOption.Text != "")
                        //    {
                        //        StrSql = "SELECT PoAmdNo,PoAmdDate,PoNo,PartyName FROM Tbl_POSupplierAmdHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode ='" + txtOption.Text + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "SELECT PoAmdNo,PoAmdDate,PoNo,PartyName FROM Tbl_POSupplierAmdHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "PoAmdNo", "PoAmdDate", this, "where", "PurchaseOrder Amendment  No", "PurchaseOrder Amendment Date", "Desc", "PoNo", "Purchase Order No", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}

                    }
                    #endregion

                    #region Sales


                    else if (MdlAuto.StrReportVar == "InvoiceStk")
                    {
                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerName from ViwVinvoice";
                        SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "", "Invoice No", "Invoice Date", "Asc", "CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "Invoice")
                    {
                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerName from ViwVinvoice";
                        SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "", "Invoice No", "Invoice Date", "Asc", "CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "RptProject")
                    {
                        StrSql = "select distinct ProjectCode, ProjectName from Tbl_ProjectMaster";
                        SW.SWComSearch(StrSql, "", "ProjectCode", "ProjectName", this, "", "Project Code", "Project Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptWorkOrder")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct WorkOrderNo,WorkOrderDate from Tbl_WorkOrderHt where CustomerCode='" + txtBased.Text + "' And AccountYear='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "WorkOrderNo", "WorkOrderDate", this, "where", "WorkOrder No", "WorkOrder Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct WorkOrderNo,WorkOrderDate from Tbl_WorkOrderHt Where AccountYear='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "WorkOrderNo", "WorkOrderDate", this, "where", "WorkOrder No", "WorkOrder Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct A.CustomerCode,CustomerName from Tbl_WorkOrderHt A,Tbl_CustomerHt B  where A.CustomerCode=B.CustomerCode And WorkOrderNo='" + txtOption.Text + "' and AccountYear='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "A.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct A.CustomerCode,CustomerName from Tbl_WorkOrderHt A,Tbl_CustomerHt B Where A.CustomerCode=B.CustomerCode And AccountYear='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "A.CustomerCode", "CustomerName", this, "Where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }
                    else if (MdlAuto.StrReportVar == "Rptinvoice")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct InvoiceNo,InvoiceDate from Tbl_InvoiceHt where ProjectCode='" + txtBased.Text + "' and AccountYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct InvoiceNo,InvoiceDate from Tbl_InvoiceHt Where AccountYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct A.ProjectCode,ProjectName from Tbl_InvoiceHt A,Tbl_ProjectMaster B Where A.ProjectCode=B.ProjectCode and InvoiceNo='" + txtOption.Text + "' and AccountYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "A.ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct A.ProjectCode,ProjectName from Tbl_InvoiceHt A,Tbl_ProjectMaster B Where A.ProjectCode=B.ProjectCode and AccountYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "A.ProjectCode", "ProjectName", this, "Where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }
                    else if (MdlAuto.StrReportVar == "Rptsalesregister")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct CustomerCode,CustomerName from ViwSalesRegister where ProjectCode='" + txtBased.Text + "'";
                                SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct CustomerCode,CustomerName from ViwSalesRegister";
                                SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }

                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct ProjectCode,ProjectName from ViwSalesRegister  where CustomerCode='" + txtOption.Text + "'";
                                SW.SWComSearch(StrSql, "", "ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct ProjectCode,ProjectName from ViwInvoiceSumProj";
                                SW.SWComSearch(StrSql, "", "ProjectCode", "ProjectName", this, "", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }

                        }
                    }
                    else if (MdlAuto.StrReportVar == "RptsalesregisterCust")
                    {
                        StrSql = "select distinct CustomerCode,CustomerName from ViwSalesRegister";
                        SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Rptproductvssum")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct ProjectCode,ProjectName from viwprojectactualvsinvoice where InvoiceNo='" + txtBased.Text + "'";
                                SW.SWComSearch(StrSql, "", "ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct ProjectCode,ProjectName from viwprojectactualvsinvoice";
                                SW.SWComSearch(StrSql, "", "ProjectCode", "ProjectName", this, "", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }

                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct InvoiceNo,InvoiceDate from viwprojectactualvsinvoice where ProjectCode='" + txtOption.Text + "'";
                                SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct InvoiceNo,InvoiceDate from viwprojectactualvsinvoice";
                                SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }

                        }
                    }
                    else if (MdlAuto.StrReportVar == "InvoiceSummery")
                    {
                        StrSql = "select distinct ProjectCode,ProjectName from ViwInvSumm";
                        SW.SWComSearch(StrSql, "", "ProjectCode", "ProjectName", this, "", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptinvoiceVoucher")
                    {
                        StrSql = "select distinct InvoiceNo,InvoiceDate from Tbl_InvoiceHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Time Sheet
                    else if (MdlAuto.StrReportVar == "WeeklyTimeSheet")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (TxtWeekNo.Text == "")
                            {
                                StrSql = "select distinct a.EmployeeCode,EmployeeName  from Tbl_WeeklyTimeSheetHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and AccountYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.EmployeeCode,EmployeeName  from Tbl_WeeklyTimeSheetHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and AccountYear='" + MdlAuto.StrAccYear + "' and WeekNo='" + TxtWeekNo.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 3)
                        {
                            if (txtOption.Text == "")
                            {
                                StrSql = "select distinct WeekNo,FromDate,ToDate from Tbl_WeeklyTimeSheetHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct WeekNo,FromDate,ToDate from Tbl_WeeklyTimeSheetHt where EmployeeCode='" + txtOption.Text + "' and AccountYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "WeekNo", "FromDate", this, "where", "Week No", "From Date", "Desc", "ToDate", "To Date", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RateSetting")
                    {
                        StrSql = "select distinct a.ProjectCode,ProjectName from Tbl_RateSettingHt a,Tbl_ProjectMaster b where a.ProjectCode=b.ProjectCode";
                        SW.SWComSearch(StrSql, "", "a.ProjectCode", "ProjectName", this, "Where", "Project Code", "Project Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select TimeSheetNo,TimeSheetDate from Tbl_TimeSheetSummaryHt where AccountYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select TimeSheetNo,TimeSheetDate from Tbl_TimeSheetSummaryHt where AccountYear='" + MdlAuto.StrAccYear + "' and CustomerCode='" + txtBased.Text + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select TimeSheetNo,TimeSheetDate from Tbl_TimeSheetSummaryHt where AccountYear='" + MdlAuto.StrAccYear + "' and CustomerCode='" + txtBased.Text + "'and ProjectCode='" + TxtBase2.Text + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select TimeSheetNo,TimeSheetDate from Tbl_TimeSheetSummaryHt where AccountYear='" + MdlAuto.StrAccYear + "'and ProjectCode='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "TimeSheetNo", "TimeSheetDate", this, "where", "Time Sheet No", "Time Sheet Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select a.CustomerCode,CustomerName from Tbl_TimeSheetSummaryHt a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and AccountYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select a.CustomerCode,CustomerName from Tbl_TimeSheetSummaryHt a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and AccountYear='" + MdlAuto.StrAccYear + "'and TimeSheetNo='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select a.CustomerCode,CustomerName from Tbl_TimeSheetSummaryHt a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and AccountYear='" + MdlAuto.StrAccYear + "'and TimeSheetNo='" + txtOption.Text + "'and ProjectCode='" + TxtBase2.Text + "' ";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select a.CustomerCode,CustomerName from Tbl_TimeSheetSummaryHt a,Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode and AccountYear='" + MdlAuto.StrAccYear + "'and ProjectCode='" + TxtBase2.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select a.ProjectCode,ProjectName from Tbl_TimeSheetSummaryHt a,Tbl_ProjectMaster b where a.ProjectCode=b.ProjectCode and AccountYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "select a.ProjectCode,ProjectName from Tbl_TimeSheetSummaryHt a,Tbl_ProjectMaster b where a.ProjectCode=b.ProjectCode and AccountYear='" + MdlAuto.StrAccYear + "'and TimeSheetNo='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "select a.ProjectCode,ProjectName from Tbl_TimeSheetSummaryHt a,Tbl_ProjectMaster b where a.ProjectCode=b.ProjectCode and AccountYear='" + MdlAuto.StrAccYear + "'and TimeSheetNo='" + txtOption.Text + "'and a.CustomerCode='" + txtBased.Text + "' ";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "select a.ProjectCode,ProjectName from Tbl_TimeSheetSummaryHt a,Tbl_ProjectMaster b where a.ProjectCode=b.ProjectCode and AccountYear='" + MdlAuto.StrAccYear + "'and a.CustomerCode='" + txtBased.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                    else if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct A.EmployeeCode,EmployeeName from ViwDailyTimeSheetProject A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode And ProjectCode='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct A.EmployeeCode,EmployeeName from ViwDailyTimeSheetProject A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode";
                            }
                            SW.SWComSearch(StrSql, "", "A.EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct A.ProjectCode,ProjectName from ViwDailyTimeSheetProject A,Tbl_ProjectMaster B where A.ProjectCode=B.ProjectCode And EmployeeCode='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct A.ProjectCode,ProjectName from ViwDailyTimeSheetProject A,Tbl_ProjectMaster B where A.ProjectCode=B.ProjectCode";
                            }
                            SW.SWComSearch(StrSql, "", "A.ProjectCode", "ProjectName", this, "where", "Project Code", "Project Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    #endregion

                    #region Quality

                    else if (MdlAuto.StrReportVar == "Inspection")
                    {
                        StrSql = "SELECT distinct InspNo,InspDt,PartyName FROM TBL_SUPPINSPHD A,Tbl_VendorHd B where A.SuppCode=B.PartyCode";
                        SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "PartyName", "Party Name", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "PredisInspection")
                    {
                        StrSql = " select distinct a.InvoiceNo,a.InvoiceDate,a.CustomerName,b.ItemName from Tbl_PredisInspHd a ,Tbl_ItemHd b,Tbl_PredisFinalInspDetails c where a.EntryNo=c.EntryNo and a.PartCode=b.ItemCode and  a.AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "'";
                        SW.SWComSearch(StrSql, "", "a.InvoiceNo", "a.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "a.CustomerName", "Customer Name", "b.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "SuppInspPnd")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode ,b.LocationName  from VIWSUPPGRNPND a, Tbl_Location b where a.LocationCode=b.LocationCode and a.SupplierCode ='" + txtBased.Text + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode ,b.LocationName  from VIWSUPPGRNPND a, Tbl_Location b where a.LocationCode=b.LocationCode";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct SupplierCode,SupplierName  from VIWSUPPGRNPND where LocationCode ='" + txtOption.Text + "'";
                                SW.SWComSearch(StrSql, "", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                StrSql = "select distinct SupplierCode,SupplierName  from VIWSUPPGRNPND";
                                SW.SWComSearch(StrSql, "", "SupplierCode", "SupplierName", this, "", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            return;
                        }
                    }
                    #endregion

                    #region Stores


                    else if (MdlAuto.StrReportVar == "SCStock")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode ,b.LocationName  from Tbl_ScStock a, Tbl_Location b where a.LocationCode=b.LocationCode and a.ScCode ='" + txtBased.Text + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode ,b.LocationName  from Tbl_Scstock a, Tbl_Location b where a.LocationCode=b.LocationCode";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.ItemCode,b.ItemName  from Tbl_ScStock a, Tbl_ItemHd  b where a.ItemCode =b.ItemCode and a.Qty>0 and  a.LocationCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.Itemcode,b.ItemName  from Tbl_ScStock a,Tbl_ItemHd b where  a.ItemCode =b.ItemCode and Qty>0";
                            }
                            SW.SWComSearch(StrSql, "", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "SupplierGRN")
                    {
                        StrSql = "SELECT GrnNo,GrnDate,SupplierCode,SupplierName FROM Tbl_SupGrnHd A where AccYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "GrnNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "SuppGRNSummary")
                    {
                        StrSql = "SELECT Distinct SupplierCode,SupplierName FROM Tbl_SupGrnHd A where AccYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    #endregion

                }/// End Of Call Search
                /// 
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        #endregion

        private void txtOption_Enter(object sender, System.EventArgs e)
        {
            if (MdlAuto.StrReportVar != "AttendanceDetailsEmp" && MdlAuto.StrReportVar != "OTClaimEmp")
            {
                SW.VisibleF1Hlp(txtOption, lblOptionF1, 0);
            }
        }
        
        private void txtOption_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            try
            {
                if (MdlAuto.StrReportVar != "AttendanceDetailsEmp" && MdlAuto.StrReportVar != "OTClaimEmp")
                {
                    strOptBase = 0;
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        strOptBase = 0;
                        Callsearch();
                        FrmView FrmV = new FrmView(this, "REPORT");
                        FrmV.Show(this);
                    }
                    {
                        e.Handled = true;
                    }
                }
                else
                {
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

        private void txtOption_Validated(object sender, System.EventArgs e)
        {
            if (MdlAuto.StrReportVar != "AttendanceDetailsEmp" && MdlAuto.StrReportVar != "OTClaimEmp")
            {
                lblOptionF1.Visible = false;
            }
        }

        private void txtBased_DoubleClick(object sender, System.EventArgs e)
        {
            try
            {
                strOptBase = 1;
                //KeyName = ("").ToString();
                //CallSearchKeyName("FrmRpt");
                Callsearch();
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "REPORT");
                //FrmV.Visible = false;
                FrmV.Show(this);
                //frmview.New1(this, "FrmRpt");
                //frmview.ShowDialog();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtBased_Enter(object sender, System.EventArgs e)
        {
            SW.VisibleF1Hlp(txtBased, lblOptionF1, 0);
            //lblBasef1.Visible = true;
        }

        private void txtBased_KeyDown(object sender, System.Windows.Forms.KeyEventArgs e)
        {
            try
            {
                strOptBase = 1;
                if (Convert.ToInt32(e.KeyCode) == Convert.ToInt32(Keys.F1))
                {
                    if ((int)e.KeyCode == (int)Keys.F1)
                    {
                        Callsearch();
                        FrmView FrmV = new FrmView(this, "REPORT");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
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

        private void txtBased_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            try
            {
               strOptBase = 1;
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    strOptBase = 1;
                    //CallSearchKeyName("FrmRpt");
                    Callsearch();
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "REPORT");
                    FrmV.Show(this);
                    //FrmV.ShowDialog();
                }
                {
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

        private void txtBased_Validated(object sender, System.EventArgs e)
        {
            //lblBasef1.Visible = false;
        }

        private void txtdtfrom_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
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

        private void txtdtto_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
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

          
        private void OptParticular_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (OptParticular.Checked == true)
                {
                    txtOption.Visible = true;
                    txtBased.Visible = true;
                    lblOption.Visible = true;
                    lblBase.Visible = true;
                    txtOption.Text = "";
                    txtBased.Text = "";

                    if (MdlAuto.intOptBet == 1)
                    {
                        OptBetweenDates.Visible = true;
                    }
                    if (MdlAuto.intOptBas == 1)
                    {
                        lblBase.Visible = true;
                        txtBased.Visible = true;
                    }
                    else
                    {
                        lblBase.Visible = false;
                        txtBased.Visible = false;
                        LblBase2.Visible = false;
                        TxtBase2.Visible = false;
                        lblOption.Visible = true;

                    }
                    if (MdlAuto.StrReportVar == "Rptsalesregister")
                    {
                        if (txtOption.Text == "" && txtBased.Text != "")
                        {
                            MdlAuto.StrRptName = "Reports\\InvoiceSummaryProj.rpt";
                        }
                        else
                        {
                            MdlAuto.StrRptName = "Reports\\SalesRegister.rpt";
                        }
                    }
                    if (MdlAuto.StrReportVar == "WeeklyTimeSheet")
                    {
                        TxtYear.Visible = true;
                        LblTo.Visible = true;
                        LblTo.Text = "Year";
                        TxtWeekNo.Visible = true;
                        LblFrom.Text = "Week No";
                        LblFrom.Visible = true;
                    }
                    else
                    {
                        LblFrom.Visible = false;
                        TxtYear.Visible = false;
                        LblTo.Visible = false;
                        TxtWeekNo.Visible = false;
                    }
                    if (MdlAuto.StrReportVar == "PFEmployeeMaster")
                    {
                        lblOption.Visible = false;
                        lblOptionF1.Visible = false;
                        txtOption.Visible = false;
                        LblFrom.Text = "Month";
                        LblTo.Text = "Year";
                        LblFrom.Visible = true;
                        LblTo.Visible = true;
                        CmbMonth.Visible = true;
                        TxtYear.Visible = true;
                        CmbMonth.Focus();
                        TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                    }
                    if (MdlAuto.StrReportVar == "SupplierPO" || MdlAuto.StrReportVar == "SupplierPOAmendment" || MdlAuto.StrReportVar == "SupplierSch" || MdlAuto.StrReportVar == "SubConSch" || MdlAuto.StrReportVar == "SubConSchAmd")
                    {
                        TxtBase2.Clear();
                        LblBase2.Text = MdlAuto.strBaseNamedescription;
                        TxtBase2.Visible = true;
                        LblBase2.Visible = true;
                    }
                  
                    if (MdlAuto.StrReportVar == "EPF")
                    {
                        CmbMonth.Visible = false;
                        return;
                    }
                    if (MdlAuto.StrReportVar == "RptCustRecpt")
                    {
                        lblOption.Text = "Receipt No";
                    }
                }
                else
                {
                    txtdtfrom.Visible = false;
                    txtdtto.Visible = false;
                    LblFrom.Visible = false;
                    LblTo.Visible = false;
                    DTPFrom.Visible = false;
                    DTPTo.Visible = false;
                    txtOption.Visible = false;
                    txtBased.Visible = false;
                    lblOption.Visible = false;
                    lblBase.Visible = false;
                    //Txtyear.Visible = false;
                    //lblBasef1.Visible = false;
                    lblOptionF1.Visible = false;
                    //PanelParticular.Visible = false;
                    txtOption.Clear();
                    TxtBase2.Clear();
                    txtBased.Clear();
                    if (MdlAuto.StrReportVar == "PFEmployeeMaster")
                    {
                        CmbMonth.Visible = false;
                        TxtYear.Visible = false;
                    }
                    if (MdlAuto.StrReportVar == "EPF")
                    {
                        FormActivated();
                        return;
                    }
                }
                if (MdlAuto.StrReportVar == "RptTimeSheetSummary")
                {
                    txtBased.Visible = true;
                    lblBase.Text = "Customer Code";
                    lblBase.Visible = true;
                    TxtBase2.Visible = true;
                    LblBase2.Text = "Project Code";
                    LblBase2.Visible = true;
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

        private void txtOption_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.StrReportVar != "AttendanceDetailsEmp" && MdlAuto.StrReportVar != "OTClaimEmp")
                {
                    strOptBase = 0;
                    Callsearch();
                    FrmView FrmV = new FrmView(this, "REPORT");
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

        private void txtOption_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (MdlAuto.StrReportVar != "AttendanceDetailsEmp" && MdlAuto.StrReportVar != "OTClaimEmp")
                {
                    strOptBase = 0;
                    if ((int)e.KeyCode == (int)Keys.F1)
                    {
                        Callsearch();
                        FrmView FrmV = new FrmView(this, "REPORT");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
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

        private void OptBetweenDates_Leave(object sender, EventArgs e)
        {
            OptBetweenDates.Visible = true;
        }

        private void OptAll_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.intOptBet == 1)
                {
                    OptBetweenDates.Visible = true;
                }

                if (MdlAuto.StrReportVar == "Rptsalesregister")
                {
                    MdlAuto.StrRptName = "Reports\\Salesregister.rpt";
                    MdlAuto.StrRptName1 = "Reports\\Salesregister.rpt";
                }

                if (MdlAuto.StrReportVar == "LoanSummary")
                {
                    MdlAuto.StrRptName = "Reports\\LoanSumm.rpt";
                    MdlAuto.StrRptName1 = "Reports\\LoanSumm.rpt";
                }
                lblOption.Visible = false;
                txtOption.Visible = false;

                lblBase.Visible = false;
                txtBased.Visible = false;

                LblBase2.Visible = false;
                TxtBase2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }        

        private void OptParticular_Click(object sender, EventArgs e)
        {
       
        }

        private void OptBetweenDates_Click(object sender, EventArgs e)
        {

        }

        private void TxtBase2_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                strOptBase = 2;
                //KeyName = ("").ToString();
                //CallSearchKeyName("FrmRpt");
                Callsearch();
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "REPORT");
                //FrmV.Visible = false;
                FrmV.Show(this);
                //frmview.New1(this, "FrmRpt");
                //frmview.ShowDialog();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBase2_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtBase2, lblOptionF1, 0);
        }

        private void TxtBase2_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                strOptBase = 2;
                if (Convert.ToInt32(e.KeyCode) == Convert.ToInt32(Keys.F1))
                {
                    if ((int)e.KeyCode == (int)Keys.F1)
                    {
                        Callsearch();
                        FrmView FrmV = new FrmView(this, "REPORT");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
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

        private void TxtBase2_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
              strOptBase = 2;
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                   strOptBase = 2;
                    //CallSearchKeyName("FrmRpt");
                    Callsearch();
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "REPORT");
                    FrmV.Show(this);
                    //FrmV.ShowDialog();
                }
                {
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

        private void TxtBase2_Leave(object sender, EventArgs e)
        {
            lblOptionF1.Visible = false;
        }

        private void txtBased_Leave(object sender, EventArgs e)
        {
            lblOptionF1.Visible = false;
        }

        private void txtOption_Leave(object sender, EventArgs e)
        {
            lblOptionF1.Visible = false;
        }

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtYear.Text, e);
        }

        private void CmbMonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMonth_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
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

        private void DTPFrom_Validated(object sender, EventArgs e)
        {
            if (txtdtfrom.Text != "")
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

        private void BtnPreview_Click(object sender, EventArgs e)
        
        {
            try
            {
                MdlAuto.StrRptMonth = "'" + CmbMonth.Text + "'";
                MdlAuto.StrRptYear = "'" + TxtYear.Text + "'";
                StrRptDest = "Preview";

                if (MdlAuto.StrReportVar == "EPF" && OptParticular.Checked == true)
                {
                    MdlAuto.StrRptName = "Reports//EPFParticular.rpt";
                    MdlAuto.StrRptName1 = "Reports//EPFParticular.rpt";
                }
                if (MdlAuto.StrReportVar == "EPF" && OptParticular.Checked == false)
                {
                    MdlAuto.StrRptName = "Reports//EPFAll.rpt";
                    MdlAuto.StrRptName1 = "Reports//EPFAll.rpt";
                }

                if (MdlAuto.StrReportVar == "FGList")
                {
                    if (txtOption.Text == "")
                    {

                        MessageBox.Show("Location Code Should Be Must", SW.strCompanyName);
                        return;
                    }
                }

                if (MdlAuto.StrReportVar == "PFEmployeeMaster")
                {
                    String strFormula = "";
                    if (CmbMonth.Text != "" && TxtYear.Text != "")
                    {
                        strFormula = ("({ViwPFEmpMaster.PFMonth} = '") + CmbMonth.Text + "')";
                        strFormula = strFormula + " and ({ViwPFEmpMaster.PFYear}=" + TxtYear.Text + ")";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    else
                    {
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                }
                if (ValidateThis())
                {
                    if (MdlAuto.StrReportVar == "Rptsalesregister")
                    {
                        if (txtOption.Text == "" && txtBased.Text != "")
                        {
                            MdlAuto.StrRptName = "Reports\\InvoiceSummaryProj.rpt";
                        }
                        else
                        {
                            MdlAuto.StrRptName = "Reports\\SalesRegister.rpt";
                        }
                    }
                    if (MdlAuto.StrReportVar == "RptEmployeeAttendanceDet")
                    {
                        int Counts = SW.ChkRecordsThree("Tbl_Attendance", "Left(DateName(MM,AttendanceDate),3)", CmbMonth.Text, "Year(AttendanceDate)", TxtYear.Text, "EmployeeCode", txtOption.Text);
                        if (Counts > 0)
                        {
                            con = SW.SwotConnection();
                            con.Open();
                            string qry1 = "USPI_ADDLeaveDaysOnly '" + CmbMonth.Text + "','" + TxtYear.Text + "'";
                            cmd = new SqlCommand(qry1, con);
                            cmd.ExecuteNonQuery();
                            con.Close();
                            con = SW.SwotConnection();
                            con.Open();
                            string qry2 = "USPI_AttendaceDetRpt '" + txtOption.Text + "','" + CmbMonth.Text + "','" + TxtYear.Text + "'";
                            cmd = new SqlCommand(qry2, con);
                            cmd.ExecuteNonQuery();
                            con.Close();
                            String strFormula = ("({ViwAttendaceDetRpt.AttMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({ViwAttendaceDetRpt.AttYear}=" + TxtYear.Text + ")";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else
                        {
                            MessageBox.Show("No records found", CompanyName);
                            return;
                        }
                    }
                    if (MdlAuto.StrReportVar == "EmpAttendanceAgg")
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        string qry1 = "USPS_AttendanceAgg '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MMM/yyyy") + "'";
                        cmd = new SqlCommand(qry1, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        String strFormula = "";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", txtdtfrom.Text, "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (MdlAuto.StrReportVar == "EPF")
                    {
                        if (OptAll.Checked == true)
                        {
                            int Count1 = SW.ChkRecords("ViwEPF");
                            if (Count1 > 0)
                            {
                                String strFormula = "";
                                if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                                {
                                    strFormula = ("({ViwEPF.PMonth} = '") + CmbMonth.Text + "')";
                                    strFormula = strFormula + " and ({ViwEPF.PYear}=" + TxtYear.Text + ")";
                                    strFormula = strFormula + " and ({ViwEPF.EmployeeCode}='" + txtOption.Text + "')";
                                }
                                else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                                {
                                    strFormula = ("({ViwEPF.PMonth} = '") + CmbMonth.Text + "')";
                                    strFormula = strFormula + " and ({ViwEPF.PYear}=" + TxtYear.Text + ")";
                                }
                                FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                                return;
                            }
                            else
                            {
                                MessageBox.Show("No Records Found", CompanyName);
                                return;
                            }
                        }
                    }
                    if (MdlAuto.StrReportVar == "SalaryTransferBank")
                    {
                        String strFormula = "";
                        if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                        {
                            strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                            strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}='" + txtOption.Text + "')";
                        }
                        else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                        {
                            strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                            strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}<>'')";
                        }
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (MdlAuto.StrReportVar == "ProfesstionalTax")
                    {
                        String strFormula = "";
                        if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                        {
                            strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.EmployeeCode}='" + txtOption.Text + "')";
                        }
                        else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                        {
                            strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                        }
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }

                    if (MdlAuto.StrReportVar == "RptSalaryProcess")
                    {
                        String strFormula = "";
                        if (CmbMonth.Text != "" && TxtYear.Text != "")
                        {
                            strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbMonth.Text == "" && TxtYear.Text == "")
                        {
                            MessageBox.Show("Please Select Month & Year", CompanyName);
                            return;
                        }
                        else if (CmbMonth.Text == "" && TxtYear.Text != "")
                        {
                            MessageBox.Show("Please Select Month ", CompanyName);
                            return;
                        }
                        else if (CmbMonth.Text != "" && TxtYear.Text == "")
                        {
                            MessageBox.Show("Please Select Year", CompanyName);
                            return;
                        }
                    }


                    if (MdlAuto.StrReportVar == "OTClaim" || MdlAuto.StrReportVar == "OTClaimEmp")
                    {
                        int Counts = SW.ChkRecordsTwo("ViwOTClaim", "AttMonth", CmbMonth.Text, "AttYear", TxtYear.Text);
                        if (Counts > 0)
                        {
                            //con = SW.SwotConnection();
                            //con.Open();
                            //string qry1 = "USPI_ADDLeaveDaysOnly '" + CmbMonth.Text + "','" + TxtYear.Text + "'";
                            //cmd = new SqlCommand(qry1, con);
                            //cmd.ExecuteNonQuery();
                            //con.Close();
                            //con = SW.SwotConnection();
                            //con.Open();
                            //string qry2 = "USPI_AttendaceDetRpt '" + txtOption.Text + "','" + CmbMonth.Text + "','" + TxtYear.Text + "'";
                            //cmd = new SqlCommand(qry2, con);
                            //cmd.ExecuteNonQuery();
                            //con.Close();
                            String strFormula = strFormula = "({ViwOTClaim.AttendanceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(txtdtfrom.Text).Year)) + "," + Convert.ToString((Convert.ToDateTime(txtdtfrom.Text).Month)) + "," + Convert.ToString(Convert.ToDateTime(txtdtfrom.Text).Day) + ",00,00,00) and {ViwOTClaim.AttendanceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Day) + ",00,00,00) )  ";
                            if (txtOption.Text != "")
                            {
                                strFormula = strFormula + " and ({ViwOTClaim.EmployeeCode}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = strFormula + " and ({ViwOTClaim.Status}<>'')";
                            }
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", txtdtfrom.Text, txtdtto.Text, 1, "");
                            frmreport1.Show();
                            return;
                        }
                        else
                        {
                            MessageBox.Show("No records found", CompanyName);
                            return;
                        }
                    }


                    if (MdlAuto.StrReportVar == "OTPermission")
                    {
                        int Counts = SW.ChkRecordsTwo("ViwOTPermissionRegister", "AttMonth", CmbMonth.Text, "AttYear", TxtYear.Text);
                        if (Counts > 0)
                        {
                            String strFormula = strFormula = "({ViwOTPermissionRegister.AttendanceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(txtdtfrom.Text).Year)) + "," + Convert.ToString((Convert.ToDateTime(txtdtfrom.Text).Month)) + "," + Convert.ToString(Convert.ToDateTime(txtdtfrom.Text).Day) + ",00,00,00) and {ViwOTPermissionRegister.AttendanceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Day) + ",00,00,00) )  ";
                            if (txtOption.Text != "")
                            {
                                strFormula = strFormula + " and ({ViwOTPermissionRegister.EmployeeCode}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = strFormula + " and ({ViwOTPermissionRegister.Status}<>'')";
                            }
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", txtdtfrom.Text, txtdtto.Text, 1, "");
                            frmreport1.Show();
                            return;
                        }
                        else
                        {
                            MessageBox.Show("No records found", CompanyName);
                            return;
                        }
                    }
                    if (MdlAuto.StrReportVar == "LateCountLOP")
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        string qry2 = "USPS_LateCountLOP '" + MonthNo + "','" + TxtYear.Text + "'";
                        cmd = new SqlCommand(qry2, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        int Counts = SW.ChkRecords(MdlAuto.StrTbName);
                        if (Counts > 0)
                        {
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, "", "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else
                        {
                            MessageBox.Show("No records found", CompanyName);
                            return;
                        }
                    }
                    if (MdlAuto.StrReportVar == "LOPDetails")
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        string qry2 = "uspS_SALARYPROCESSLOP '" + CmbMonth.Text + "','" + TxtYear.Text + "','" + MdlAuto.StrAccYear + "','Employee'";
                        cmd = new SqlCommand(qry2, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        String strFormula = ("({ViwLOPRpt.PMonth} = '") + CmbMonth.Text + "')";
                        strFormula = strFormula + " and ({ViwLOPRpt.PYear}=" + TxtYear.Text + ")";
                        int Counts = SW.ChkRecords(MdlAuto.StrTbName);
                        if (Counts > 0)
                        {
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else
                        {
                            MessageBox.Show("No records found", CompanyName);
                            return;
                        }
                    }
                    //if (OptBetweenDates.Checked == true)
                    //{
                    //    int BCount = SW.ChkRecordsBetween(MdlAuto.StrTbName,);
                    //}
                    if (ChkCumulative.Checked == true)
                    {
                        MdlAuto.StrParameterFlag = "1";
                    }
                    else
                    {
                        MdlAuto.StrParameterFlag = "0";
                    }
                    if (txtBased.Text != "" && txtOption.Text != "")
                    {
                        MdlAuto.StrParameter = "SubProject";
                    }
                    else if (txtBased.Text == "" && txtOption.Text == "")
                    {
                        MdlAuto.StrParameter = "MainProject";
                    }
                    else if (txtBased.Text == "" && txtOption.Text != "")
                    {
                        MdlAuto.StrParameter = "Employee";
                    }
                    else if (txtBased.Text != "" && txtOption.Text == "")
                    {
                        MdlAuto.StrParameter = "SubProject";
                    }
                    RepCall();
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

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            try
            {
                MdlAuto.StrRptMonth = "'" + CmbMonth.Text + "'";
                MdlAuto.StrRptYear = "'" + TxtYear.Text + "'";
                StrRptDest = "Print";
                if (MdlAuto.StrReportVar == "EPF" && OptParticular.Checked == true)
                {
                    MdlAuto.StrRptName = "Reports//EPFParticular.rpt";
                    MdlAuto.StrRptName1 = "Reports//EPFParticular.rpt";
                }
                if (MdlAuto.StrReportVar == "EPF" && OptParticular.Checked == false)
                {
                    MdlAuto.StrRptName = "Reports//EPFAll.rpt";
                    MdlAuto.StrRptName1 = "Reports//EPFAll.rpt";
                }



                if (MdlAuto.StrReportVar == "FGList")
                {
                    if (txtOption.Text == "")
                    {

                        MessageBox.Show("Location Code Should Be Must", SW.strCompanyName);
                        return;
                    }


                }


                if (MdlAuto.StrReportVar == "PFEmployeeMaster")
                {
                    String strFormula = "";
                    if (CmbMonth.Text != "" && TxtYear.Text != "")
                    {
                        strFormula = ("({ViwPFEmpMaster.PFMonth} = '") + CmbMonth.Text + "')";
                        strFormula = strFormula + " and ({ViwPFEmpMaster.PFYear}=" + TxtYear.Text + ")";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    else
                    {
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                }
                else if (MdlAuto.StrReportVar == "RptCSV")
                {
                    //int Count = SW.ChkRecordsTwo(MdlAuto.StrTbName, "PMonth", CmbMonth.Text, "PYear", TxtYear.Text);
                    //if (Count > 0)
                    //{
                    //String strFormula = "";
                    //strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                    //strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                    //strFormula = strFormula + " and ({Tbl_SalaryProcess.EmployeeCode}='" + txtOption.Text + "')";
                    //FrmRptView FrmRptView = new FrmRptView("Reports//CSVDetails.rpt", strFormula, "Bt", "", "", 0, "CSV");
                    //FrmRptView.Show();
                    //}
                }
                if (ValidateThis())
                {
                    if (MdlAuto.StrReportVar == "Rptsalesregister")
                    {
                        if (txtOption.Text == "" && txtBased.Text != "")
                        {
                            MdlAuto.StrRptName1 = "Reports\\InvoiceSummaryProj.rpt";
                        }
                        else
                        {
                            MdlAuto.StrRptName1 = "Reports\\SalesRegister.rpt";
                        }
                    }
                    if (MdlAuto.StrReportVar == "RptEmployeeAttendanceDet")
                    {
                        int Counts = SW.ChkRecordsThree("Tbl_Attendance", "Left(DateName(MM,AttendanceDate),3)", CmbMonth.Text, "Year(AttendanceDate)", TxtYear.Text, "EmployeeCode", txtOption.Text);
                        if (Counts > 0)
                        {
                            con = SW.SwotConnection();
                            con.Open();
                            string qry1 = "USPI_ADDLeaveDaysOnly '" + CmbMonth.Text + "','" + TxtYear.Text + "'";
                            cmd = new SqlCommand(qry1, con);
                            cmd.ExecuteNonQuery();
                            con.Close();
                            con = SW.SwotConnection();
                            con.Open();
                            string qry2 = "USPI_AttendaceDetRpt '" + txtOption.Text + "','" + CmbMonth.Text + "','" + TxtYear.Text + "'";
                            cmd = new SqlCommand(qry2, con);
                            cmd.ExecuteNonQuery();
                            con.Close();
                            String strFormula = ("({ViwAttendaceDetRpt.AttMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({ViwAttendaceDetRpt.AttYear}=" + TxtYear.Text + ")";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else
                        {
                            MessageBox.Show("No records found", CompanyName);
                            return;
                        }
                    }
                    if (MdlAuto.StrReportVar == "EmpAttendanceAgg")
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        string qry1 = "USPS_AttendanceAgg '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MMM/yyyy") + "'";
                        cmd = new SqlCommand(qry1, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        String strFormula = "";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", txtdtfrom.Text, "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (MdlAuto.StrReportVar == "EPF")
                    {
                        if (OptAll.Checked == true)
                        {
                            int Count1 = SW.ChkRecords("ViwEPF");
                            if (Count1 > 0)
                            {
                                String strFormula = "";
                                if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                                {
                                    strFormula = ("({ViwEPF.PMonth} = '") + CmbMonth.Text + "')";
                                    strFormula = strFormula + " and ({ViwEPF.PYear}=" + TxtYear.Text + ")";
                                    strFormula = strFormula + " and ({ViwEPF.EmployeeCode}='" + txtOption.Text + "')";
                                }
                                else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                                {
                                    strFormula = ("({ViwEPF.PMonth} = '") + CmbMonth.Text + "')";
                                    strFormula = strFormula + " and ({ViwEPF.PYear}=" + TxtYear.Text + ")";
                                }
                                FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                                return;
                            }
                            else
                            {
                                MessageBox.Show("No Records Found", CompanyName);
                                return;
                            }
                        }
                    }
                    if (MdlAuto.StrReportVar == "SalaryTransferBank")
                    {
                        String strFormula = "";
                        if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                        {
                            strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                            strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}='" + txtOption.Text + "')";
                        }
                        else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                        {
                            strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                            strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}<>'')";
                        }
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (MdlAuto.StrReportVar == "ProfesstionalTax")
                    {
                        String strFormula = "";
                        if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                        {
                            strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.EmployeeCode}='" + txtOption.Text + "')";
                        }
                        else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                        {
                            strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                        }
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (MdlAuto.StrReportVar == "RptSalaryProcess")
                    {
                        String strFormula = "";
                        if (CmbMonth.Text != "" && TxtYear.Text != "")
                        {
                            strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                            strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbMonth.Text == "" && TxtYear.Text == "")
                        {
                            MessageBox.Show("Please Select Month & Year", CompanyName);
                            return;
                        }
                        else if (CmbMonth.Text == "" && TxtYear.Text != "")
                        {
                            MessageBox.Show("Please Select Month ", CompanyName);
                            return;
                        }
                        else if (CmbMonth.Text != "" && TxtYear.Text == "")
                        {
                            MessageBox.Show("Please Select Year", CompanyName);
                            return;
                        }
                    }
                    if (MdlAuto.StrReportVar == "OTClaim" || MdlAuto.StrReportVar == "OTClaimEmp")
                    {
                        int Counts = SW.ChkRecordsTwo("ViwOTClaim", "AttMonth", CmbMonth.Text, "AttYear", TxtYear.Text);
                        if (Counts > 0)
                        {
                            //con = SW.SwotConnection();
                            //con.Open();
                            //string qry1 = "USPI_ADDLeaveDaysOnly '" + CmbMonth.Text + "','" + TxtYear.Text + "'";
                            //cmd = new SqlCommand(qry1, con);
                            //cmd.ExecuteNonQuery();
                            //con.Close();
                            //con = SW.SwotConnection();
                            //con.Open();
                            //string qry2 = "USPI_AttendaceDetRpt '" + txtOption.Text + "','" + CmbMonth.Text + "','" + TxtYear.Text + "'";
                            //cmd = new SqlCommand(qry2, con);
                            //cmd.ExecuteNonQuery();
                            //con.Close();
                            String strFormula = strFormula = "({ViwOTClaim.AttendanceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(txtdtfrom.Text).Year)) + "," + Convert.ToString((Convert.ToDateTime(txtdtfrom.Text).Month)) + "," + Convert.ToString(Convert.ToDateTime(txtdtfrom.Text).Day) + ",00,00,00) and {ViwOTClaim.AttendanceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Day) + ",00,00,00) )  ";
                            if (txtOption.Text != "")
                            {
                                strFormula = strFormula + " and ({ViwOTClaim.EmployeeCode}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = strFormula + " and ({ViwOTClaim.Status}<>'')";
                            }
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", txtdtfrom.Text, txtdtto.Text, 1, "");
                            frmreport1.Show();
                            return;
                        }
                        else
                        {
                            MessageBox.Show("No records found", CompanyName);
                            return;
                        }
                    }
                    if (MdlAuto.StrReportVar == "OTPermission")
                    {
                        int Counts = SW.ChkRecordsTwo("ViwOTPermissionRegister", "AttMonth", CmbMonth.Text, "AttYear", TxtYear.Text);
                        if (Counts > 0)
                        {
                            String strFormula = strFormula = "({ViwOTPermissionRegister.AttendanceDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(txtdtfrom.Text).Year)) + "," + Convert.ToString((Convert.ToDateTime(txtdtfrom.Text).Month)) + "," + Convert.ToString(Convert.ToDateTime(txtdtfrom.Text).Day) + ",00,00,00) and {ViwOTPermissionRegister.AttendanceDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtdtto.Text).Day) + ",00,00,00) )  ";
                            if (txtOption.Text != "")
                            {
                                strFormula = strFormula + " and ({ViwOTPermissionRegister.EmployeeCode}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = strFormula + " and ({ViwOTPermissionRegister.Status}<>'')";
                            }
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", txtdtfrom.Text, txtdtto.Text, 1, "");
                            frmreport1.Show();
                            return;
                        }
                        else
                        {
                            MessageBox.Show("No records found", CompanyName);
                            return;
                        }
                    }

                    if (MdlAuto.StrReportVar == "LateCountLOP")
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        string qry2 = "USPS_LateCountLOP '" + MonthNo + "','" + TxtYear.Text + "'";
                        cmd = new SqlCommand(qry2, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        int Counts = SW.ChkRecords(MdlAuto.StrTbName);
                        if (Counts > 0)
                        {
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, "", "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else
                        {
                            MessageBox.Show("No records found", CompanyName);
                            return;
                        }
                    }
                    if (MdlAuto.StrReportVar == "LOPDetails")
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        string qry2 = "uspS_SALARYPROCESSLOP '" + CmbMonth.Text + "','" + TxtYear.Text + "','"+MdlAuto.StrAccYear+"','Employee'";
                        cmd = new SqlCommand(qry2, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        String strFormula = ("({ViwLOPRpt.PMonth} = '") + CmbMonth.Text + "')";
                        strFormula = strFormula + " and ({ViwLOPRpt.PYear}=" + TxtYear.Text + ")";
                        int Counts = SW.ChkRecords(MdlAuto.StrTbName);
                        if (Counts > 0)
                        {
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else
                        {
                            MessageBox.Show("No records found", CompanyName);
                            return;
                        }
                    }
                    if (ChkCumulative.Checked == true)
                    {
                        MdlAuto.StrParameterFlag = "1";
                    }
                    else
                    {
                        MdlAuto.StrParameterFlag = "0";
                    }
                    if (txtBased.Text != "" && txtOption.Text != "")
                    {
                        MdlAuto.StrParameter = "SubProject";
                    }
                    else if (txtBased.Text == "" && txtOption.Text == "")
                    {
                        MdlAuto.StrParameter = "MainProject";
                    }
                    else if (txtBased.Text == "" && txtOption.Text != "")
                    {
                        MdlAuto.StrParameter = "Employee";
                    }
                    RepCall();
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

        private void FrmReport_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmReport_Load(object sender, EventArgs e)
        {
            try
            {
                this.Text = MdlAuto.Strtitle;
                lblOption.Text = MdlAuto.StrKeyFldDescription;
                lblBase.Text = MdlAuto.strBaseDescription;
                OptAll.Checked = true;
                OptBetweenDates.Visible = false;
                txtOption.Visible = false;
                txtBased.Visible = false;
                lblOption.Visible = false;
                lblBase.Visible = false;
                //Txtyear.Visible = false;
                //lblBasef1.Visible = false;
                lblOptionF1.Visible = false;
                txtdtfrom.Visible = false;
                txtdtto.Visible = false;
                LblFrom.Visible = false;
                LblTo.Visible = false;
                DTPFrom.Visible = false;
                DTPTo.Visible = false;
                //PanelParticular.Visible = false;
                if ((MdlAuto.StrReportVar == "RptSuppPay") || (MdlAuto.StrReportVar == "RptBankPay") || (MdlAuto.StrReportVar == "RptContra"))
                {
                    btnChequePrint.Visible = true;
                }
                else
                {
                    btnChequePrint.Visible = false;
                }
                OptAll.Visible = true;
                if (MdlAuto.StrReportVar == "Form19" || MdlAuto.StrReportVar == "Form10C" || MdlAuto.StrReportVar == "Form13")
                {
                    OptAll.Visible = false;
                    OptParticular.Checked = true;
                    return;
                }
                else if (MdlAuto.StrReportVar == "RptProfitLoss")
                {
                    OptBetweenDates.Checked = true;
                    lblOptionF1.Visible = false;
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    Grp.Visible = true;
                    lblOption.Visible = false;
                    txtOption.Visible = false;
                    OptLedger.Checked = true;
                }
                else if (MdlAuto.StrReportVar == "RptBalanceSheet")
                {
                    OptBetweenDates.Checked = true;
                    lblOptionF1.Visible = false;
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    Grp.Visible = true;
                    lblOption.Visible = false;
                    txtOption.Visible = false;
                    OptLedger.Checked = true;
                }


                else if ((MdlAuto.StrReportVar == "FGList"))
                {
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    Grp.Visible = false;

                    txtOption.Text = "";
                    txtBased.Text = "";
                    lblOption.Visible = true;
                    txtOption.Visible = true;
                    lblBase.Visible = true;
                    txtBased.Visible = true;
                    lblBase.Text = "Item Code";


                }



                else
                {
                    Grp.Visible = false;
                }

                if (MdlAuto.intOptBet == 1)
                {
                    OptBetweenDates.Visible = true;
                }
                if (MdlAuto.StrReportVar == "WeeklyTimeSheet")
                {
                    TxtYear.Visible = true;
                    LblTo.Visible = true;
                    LblTo.Text = "Year";
                    TxtWeekNo.Visible = true;
                    LblFrom.Text = "Week No";
                    LblFrom.Visible = true;
                    OptAll.Visible = false;
                    OptBetweenDates.Visible = false;
                    OptParticular.Checked = true;
                }
                else
                {
                    LblFrom.Visible = false;
                    TxtYear.Visible = false;
                    LblTo.Visible = false;
                    TxtWeekNo.Visible = false;
                }
                if (MdlAuto.StrReportVar == "RptVatAnnexureI" || MdlAuto.StrReportVar == "RptVatAnnexureII")
                {
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    OptBetweenDates.Visible = true;
                    OptBetweenDates.Checked = true;
                    lblOption.Visible = false;
                    lblOptionF1.Visible = false;
                    txtOption.Visible = false;
                }
                if ((MdlAuto.StrReportVar == "RptEsic"))
                {
                    OptBetweenDates.Checked = false;
                    OptBetweenDates.Visible = false;
                    lblOptionF1.Visible = false;
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    Grp.Visible = false;
                    lblOption.Visible = true;
                    txtOption.Visible = true;
                    CmbMonth.Visible = true;
                    LblFrom.Visible = true;
                    LblFrom.Text = "Month";
                    LblTo.Visible = true;
                    LblTo.Text = "Year";
                    TxtYear.Visible = true;
                }
                if ((MdlAuto.StrReportVar == "RptCSV"))
                {
                    OptBetweenDates.Checked = false;
                    OptBetweenDates.Visible = false;
                    lblOptionF1.Visible = false;
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    Grp.Visible = false;
                    lblOption.Visible = true;
                    txtOption.Visible = true;
                    CmbMonth.Visible = true;
                    TxtYear.Visible = true;
                    LblFrom.Visible = true;
                    LblTo.Visible = true;
                    LblFrom.Text = "Month";
                    LblTo.Text = "Year";

                }
                if ((MdlAuto.StrReportVar == "RptTrailBals") || (MdlAuto.StrReportVar == "RptTrailBals1") || (MdlAuto.StrReportVar == "RptTrailBalsOpen"))
                {
                    OptBetweenDates.Checked = true;
                    OptBetweenDates.Visible = false;
                    lblOptionF1.Visible = false;
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    Grp.Visible = true;
                    lblOption.Visible = false;
                    txtOption.Visible = false;
                    txtdtfrom.Text = "01/04/" + SW.STGenAccYear().ToString().Substring(0, 4);
                    if (MdlAuto.StrReportVar == "RptTrailBalsOpen")
                    {
                        txtdtfrom.Text = "01/04/" + SW.STGenAccYear().ToString().Substring(0, 4);
                        txtdtto.Text = "01/04/" + SW.STGenAccYear().ToString().Substring(0, 4);
                        LblFrom.Visible = false;
                        LblTo.Visible = false;
                        txtdtfrom.Visible = false;
                        txtdtto.Visible = false;
                        DTPFrom.Visible = false;
                        DTPTo.Visible = false;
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

        private void FrmReport_Activated(object sender, EventArgs e)
        {
            //try
            //{
            //    new FormBorderizer(this.Controls);
            //    lblOption.Text = MdlAuto.StrKeyFldDescription;
            //    lblBase.Text = MdlAuto.strBaseDescription;
            //    this.Text = MdlAuto.Strtitle;
            //    if (MdlAuto.StrReportVar == "RptTrailBals")
            //    {
            //        OptBetweenDates.Checked = true;
            //        lblOptionF1.Visible = false;
            //        OptAll.Visible = false;
            //        OptParticular.Visible = false;
            //        Grp.Visible = true;
            //        lblOption.Visible = false;
            //        txtOption.Visible = false;
            //    }
            //    else
            //    {
            //        Grp.Visible = false;
            //    }
            //    if (OptParticular.Checked == true)
            //    {
            //        //OptBetweenDates.Visible =true;
            //        txtOption.Visible = true;
            //        txtBased.Visible = true;
            //        lblOption.Visible = true;
            //        lblBase.Visible = true;
            //        //Txtyear.Visible = true;
            //        //lblBasef1.Visible = true;
            //        lblOptionF1.Visible = true;
            //        //PanelParticular.Visible = true;
            //        if (MdlAuto.intOptBas == 1)
            //        {
            //            lblBase.Visible = true;
            //            txtBased.Visible = true;
            //            //lblBasef1.Visible = true;
            //        }
            //        else
            //        {
            //            lblBase.Visible = false;
            //            txtBased.Visible = false;
            //            //lblBasef1.Visible = false;
            //        }
            //    }
            //    else if (OptBetweenDates.Checked == true)
            //    {
            //        //PanelDate.Visible = true;
            //        if (MdlAuto.intOptBas == 1)
            //        {
            //            lblBase.Visible = true;
            //            txtBased.Visible = true;
            //            //lblBasef1.Visible = true;
            //        }
            //        else
            //        {
            //            lblBase.Visible = false;
            //            txtBased.Visible = false;
            //            //lblBasef1.Visible = false;
            //        }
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

        private void FrmReport_KeyPress(object sender, KeyPressEventArgs e)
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

        private void BtnExit_Click(object sender, EventArgs e)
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

        public void FormActivated()
        {
            this.Text = MdlAuto.Strtitle;
            lblOption.Text = MdlAuto.StrKeyFldDescription;
            lblBase.Text = MdlAuto.strBaseDescription;
            OptAll.Checked = true;
            OptBetweenDates.Visible = false;
            txtOption.Visible = false;
            txtBased.Visible = false;
            lblOption.Visible = false;
            lblBase.Visible = false;
            lblOptionF1.Visible = false;
            txtdtfrom.Visible = false;
            txtdtto.Visible = false;
            LblFrom.Visible = false;
            LblTo.Visible = false;
            DTPFrom.Visible = false;
            DTPTo.Visible = false;
            ChkCumulative.Visible = false;
            ChkCumulative.Checked = false;
            lblType.Visible = false;
            CmbRptType.Visible = false;
            LblFrom.Text = "From";
            LblTo.Text = "To";
            CmbMonth.Visible = false;
            TxtYear.Visible = false; 
            GrpBRS.Visible = false;
            if ((MdlAuto.StrReportVar == "RptSuppPay") || (MdlAuto.StrReportVar == "RptBankPay") || (MdlAuto.StrReportVar == "RptContra"))
            {
                btnChequePrint.Visible = true;
            }
            else
            {
                btnChequePrint.Visible = false;
            }
            OptAll.Visible = true;

            if (MdlAuto.StrReportVar == "Leave Status")
            {
                OptAll.Visible = false;
                return;
            }
            else
            {
                Grp.Visible = false;
                OptParticular.Visible = true;
            }
            
            if (MdlAuto.intOptBet == 1)
            {
                OptBetweenDates.Visible = true;
            }
            lblOption.Text = MdlAuto.StrKeyFldDescription;
            lblBase.Text = MdlAuto.strBaseDescription;
            this.Text = MdlAuto.Strtitle;

            if ((MdlAuto.StrReportVar == "RptTrailBals") || (MdlAuto.StrReportVar == "RptTrailBals1") || (MdlAuto.StrReportVar == "RptTrailBalsOpen"))
            {
                OptBetweenDates.Checked = true;
                OptBetweenDates.Visible = false;
                lblOptionF1.Visible = false;
                OptAll.Visible = false;
                OptParticular.Visible = false;
                Grp.Visible = true;
                lblOption.Visible = false;
                txtOption.Visible = false;
            }

            else
            {
                Grp.Visible = false;
                OptParticular.Visible = true;
            }
            if (OptParticular.Checked == true)
            {
                //OptBetweenDates.Visible =true;
                txtOption.Visible = true;
                txtBased.Visible = true;
                lblOption.Visible = true;
                lblBase.Visible = true;
                //Txtyear.Visible = true;
                //lblBasef1.Visible = true;
                lblOptionF1.Visible = true;
                //PanelParticular.Visible = true;
                if (MdlAuto.intOptBas == 1)
                {
                    lblBase.Visible = true;
                    txtBased.Visible = true;
                    //lblBasef1.Visible = true;
                }
                else
                {
                    lblBase.Visible = false;
                    txtBased.Visible = false;
                    //lblBasef1.Visible = false;
                }
            }
            else if (OptBetweenDates.Checked == true)
            {
                //PanelDate.Visible = true;
                if (MdlAuto.intOptBas == 1)
                {
                    lblBase.Visible = true;
                    txtBased.Visible = true;
                    //lblBasef1.Visible = true;
                }
                else
                {
                    lblBase.Visible = false;
                    txtBased.Visible = false;
                    //lblBasef1.Visible = false;
                }
            }
            if (MdlAuto.StrReportVar == "Form19" || MdlAuto.StrReportVar == "Form10C" || MdlAuto.StrReportVar == "Form13")
            {
                OptAll.Visible = false;
                OptParticular.Checked = true;
                return;
            }
            if (MdlAuto.StrReportVar == "WeeklyTimeSheet")
            {
                TxtYear.Visible = true;
                LblTo.Visible = true;
                LblTo.Text = "Year";
                TxtWeekNo.Visible = true;
                LblFrom.Text = "Week No";
                LblFrom.Visible = true;
                OptAll.Visible = false;
                OptBetweenDates.Visible = false;
                OptParticular.Checked = true;
                return;
            }
            else
            {
                LblFrom.Visible = false;
                TxtYear.Visible = false;
                LblTo.Visible = false;
                TxtWeekNo.Visible = false;
            }
            if (MdlAuto.StrReportVar == "CompensationSchedule")
            {
                OptAll.Visible = false;
                OptParticular.Checked = true;
                return;
            }
            if (MdlAuto.StrReportVar == "AttendanceDetails" || MdlAuto.StrReportVar == "AttendanceDetailsEmp")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Checked = true;
                OptBetweenDates.Visible = false;
                if (MdlAuto.StrReportVar == "AttendanceDetailsEmp")
                {
                    txtOption.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                }
                return;
            }
            if (MdlAuto.StrReportVar == "LeaveStatus")
            {
                OptAll.Visible = false;
                OptParticular.Checked = true;
                return;
            }
            if (MdlAuto.StrReportVar == "RptDailyTimeSheet")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Checked = true;
                txtOption.Visible = false;
                lblOption.Visible = false;
                lblOptionF1.Visible = false;
                BtnPreview.Focus();
                return;
            }
            if (MdlAuto.StrReportVar == "RptEmployeeWorkedDetMonthly" || MdlAuto.StrReportVar == "Depreciation")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Checked = false;
                txtOption.Visible = false;
                lblOption.Visible = false;
                lblOptionF1.Visible = false;
                OptAll.Checked = false;
                LblFrom.Text = "Month";
                LblTo.Text = "Year";
                LblFrom.Visible = true;
                LblTo.Visible = true;
                CmbMonth.Visible = true;
                TxtYear.Visible = true;
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                CmbMonth.Focus();
                return;
            }
            else
            {
                LblFrom.Visible = false;
                TxtYear.Visible = false;
                LblTo.Visible = false;
                CmbMonth.Visible = false;
                LblFrom.Text = "From";
                LblTo.Text = "To";
            }
            if (MdlAuto.StrReportVar == "RptEmployeeAttendanceDet" || MdlAuto.StrReportVar == "OTClaim" || MdlAuto.StrReportVar == "OTClaimEmp" || MdlAuto.StrReportVar == "LateCountLOP" || MdlAuto.StrReportVar == "LOPDetails" || MdlAuto.StrReportVar == "ProfesstionalTax" || MdlAuto.StrReportVar == "OTPermission" || MdlAuto.StrReportVar == "SalaryTransferBank")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Visible = false;
                if (MdlAuto.StrReportVar == "OTClaim" || MdlAuto.StrReportVar == "OTClaimEmp" || MdlAuto.StrReportVar == "OTPermission")
                {
                    OptBetweenDates.Checked = true;
                }
                CmbMonth.SelectedIndex = -1;
                TxtYear.Text = "";
                txtOption.Clear();
                OptBetweenDates.Visible = false;
                txtdtfrom.Visible = false;
                txtdtto.Visible = false;
                DTPFrom.Visible = false;
                DTPTo.Visible = false;
                OptAll.Checked = false;
                txtOption.Visible = true;
                lblOption.Visible = true;
                lblOptionF1.Visible = true;
                LblFrom.Text = "Month";
                LblTo.Text = "Year";
                LblFrom.Visible = true;
                LblTo.Visible = true;
                CmbMonth.Visible = true;
                TxtYear.Visible = true;
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                CmbMonth.Focus();
                if (MdlAuto.StrReportVar == "OTClaimEmp")
                {
                    txtOption.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                }
                if (MdlAuto.StrReportVar == "LateCountLOP" || MdlAuto.StrReportVar == "LOPDetails")
                {
                    txtOption.Visible = false;
                    lblOption.Visible = false;
                    lblOptionF1.Visible = false;
                }
                return;
            }
            else
            {
                LblFrom.Visible = false;
                TxtYear.Visible = false;
                LblTo.Visible = false;
                CmbMonth.Visible = false;
                LblFrom.Text = "From";
                LblTo.Text = "To";
            }
            if (MdlAuto.StrReportVar == "AttendanceAggreate")
            {
                OptBetweenDates.Checked = true;
                lblOptionF1.Visible = false;
                OptAll.Visible = false;
                OptParticular.Visible = false;
                lblOption.Visible = false;
                txtOption.Visible = false;
                return;
            }
            if (MdlAuto.StrReportVar == "EmpAttendanceAgg")
            {
                OptBetweenDates.Checked = false;
                lblOptionF1.Visible = false;
                OptAll.Visible = false;
                OptParticular.Visible = false;
                lblOption.Visible = false;
                txtOption.Visible = false;
                LblFrom.Visible = true;
                txtdtfrom.Visible = true;
                LblFrom.Text = "Date";
                DTPFrom.Visible = true;
                return;
            }
            if (MdlAuto.StrReportVar == "RptMISTimeSheet")
            {
                OptBetweenDates.Checked = true;
                OptAll.Visible = false;
                OptParticular.Visible = false;
                return;
            }
            if (MdlAuto.StrReportVar == "RptEmployeeAttendanceDet" || MdlAuto.StrReportVar == "OTClaim" || MdlAuto.StrReportVar == "OTClaimEmp" || MdlAuto.StrReportVar == "LateCountLOP" || MdlAuto.StrReportVar == "LOPDetails" || MdlAuto.StrReportVar == "ProfesstionalTax" || MdlAuto.StrReportVar == "RptSalaryProcess" || MdlAuto.StrReportVar == "OTPermission" || MdlAuto.StrReportVar == "SalaryTransferBank")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Visible = false;
                if (MdlAuto.StrReportVar == "OTClaim" || MdlAuto.StrReportVar == "OTClaimEmp" || MdlAuto.StrReportVar == "OTPermission")
                {
                    OptBetweenDates.Checked = true;
                }
                CmbMonth.SelectedIndex = -1;
                TxtYear.Text = "";
                txtOption.Clear();
                OptBetweenDates.Visible = false;
                txtdtfrom.Visible = false;
                txtdtto.Visible = false;
                DTPFrom.Visible = false;
                DTPTo.Visible = false;
                OptAll.Checked = false;
                txtOption.Visible = true;
                lblOption.Visible = true;
                lblOptionF1.Visible = true;
                LblFrom.Text = "Month";
                LblTo.Text = "Year";
                LblFrom.Visible = true;
                LblTo.Visible = true;
                CmbMonth.Visible = true;
                TxtYear.Visible = true;
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                CmbMonth.Focus();
                if (MdlAuto.StrReportVar == "OTClaimEmp")
                {
                    txtOption.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                }
                if (MdlAuto.StrReportVar == "LateCountLOP" || MdlAuto.StrReportVar == "LOPDetails" || MdlAuto.StrReportVar == "RptSalaryProcess")
                {
                    txtOption.Visible = false;
                    lblOption.Visible = false;
                    lblOptionF1.Visible = false;
                }
                return;
            }
            if (MdlAuto.StrReportVar == "RptVatAnnexureI" || MdlAuto.StrReportVar == "RptVatAnnexureII")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Visible = true;
                OptBetweenDates.Checked = true;
                lblOption.Visible = false;
                lblOptionF1.Visible = false;
                txtOption.Visible = false;
            } if ((MdlAuto.StrReportVar == "RptTrailBals") || (MdlAuto.StrReportVar == "RptTrailBals1") || (MdlAuto.StrReportVar == "RptTrailBalsOpen"))
            {
                OptBetweenDates.Checked = true;
                OptBetweenDates.Visible = false;
                lblOptionF1.Visible = false;
                OptAll.Visible = false;
                OptParticular.Visible = false;
                Grp.Visible = true;
                lblOption.Visible = false;
                txtOption.Visible = false;
                txtdtfrom.Text = "01/04/"+ SW.STGenAccYear().ToString().Substring(0,4);
                if (MdlAuto.StrReportVar == "RptTrailBalsOpen")
                {
                    txtdtfrom.Text = "01/04/2013";
                    txtdtto.Text = "01/04/2013";
                    LblFrom.Visible = false;
                    LblTo.Visible = false;
                    txtdtfrom.Visible = false;
                    txtdtto.Visible = false;
                    DTPFrom.Visible = false;
                    DTPTo.Visible = false;
                }
                return;
            }
            if (MdlAuto.StrReportVar == "RptDeletedVoucher")
            {
                ChkDeletedVoucher.Visible = true;
                ChkCanceledVoucher.Visible = true;
                ChkEditedVoucher.Visible = true;
                ChkDeletedVoucher.Checked = true;
            }
            else
            {
                ChkDeletedVoucher.Visible = false;
                ChkCanceledVoucher.Visible = false;
                ChkEditedVoucher.Visible = false;
            }
            if (MdlAuto.StrReportVar == "EPF")
            {
                if (OptAll.Checked == true)
                {

                    OptAll.Visible = true;
                    OptParticular.Visible = true;
                    CmbMonth.SelectedIndex = -1;
                    TxtYear.Text = "";
                    txtOption.Clear();
                    LblFrom.Text = "Month";
                    LblTo.Text = "Year";
                    LblFrom.Visible = true;
                    LblTo.Visible = true;
                    CmbMonth.Visible = true;
                    TxtYear.Visible = true;
                    TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                    CmbMonth.Focus();
                    return;
                }
                else
                {
                    OptParticular.Visible = true;
                    txtOption.Visible = true;
                    lblOption.Visible = true;
                    TxtYear.Visible = false;
                    CmbMonth.Visible = false;
                    return;
                }
            }
            if (MdlAuto.StrReportVar == "RptBRS")
            {
                GrpBRS.Visible = true;
                RdCleared.Checked = true;
                return;
            }
            if ((MdlAuto.StrReportVar == "RptCSV"))
            {

                OptBetweenDates.Checked = false;
                OptBetweenDates.Visible = false;
                lblOptionF1.Visible = false;
                OptAll.Visible = false;
                OptParticular.Visible = false;
                Grp.Visible = false;
                lblType.Visible = true;
                lblType.Text = "Report Type";
                lblOption.Visible = true;
                txtOption.Visible = true;
                CmbMonth.Visible = true;
                TxtYear.Visible = true;
                LblFrom.Visible = true;
                CmbMonth.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("MMM");
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                LblTo.Visible = true;
                LblFrom.Text = "Month";
                LblTo.Text = "Year";
                CmbRptType.Visible = true;
               
            }
            if ((MdlAuto.StrReportVar == "RptEsic"))
            {

                OptBetweenDates.Checked = false;
                OptBetweenDates.Visible = false;
                lblOptionF1.Visible = false;
                OptAll.Visible = false;
                OptParticular.Visible = false;
                Grp.Visible = false;
                lblOption.Visible = true;
                txtOption.Visible = true;
                CmbMonth.Visible = true;
                CmbMonth.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("MMM");
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                LblFrom.Visible = true;
                LblFrom.Text = "Month";
                LblTo.Visible = true;
                LblTo.Text = "Year";
                TxtYear.Visible = true;
                txtBased.Visible = true;
                lblBase.Visible = true;

            }
        }
        public void profitandloss()
        {
            tbforprofitandloss();
            string sql = "";
            sql = "delete from tAcPL";
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();

            int countdr = 1;
            int countcr = 1;
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            sql = "select particulars,accounttype,amount,AccYear,acccode from Tbl_TrailBalance where acccode in (select Acccode from Tbl_Account where FallsUnder='Direct Expenses' or FallsUnder='Direct Incomes' or FallsUnder='Indirect Incomes' or FallsUnder='Trading Income' or FallsUnder='Indirect Expenses' or FallsUnder='Trading Expenses') group by acccode,accounttype,particulars,amount,AccYear";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            int intcnt = dsnew.Tables[0].Rows.Count;
            if (dsnew.Tables[0].Rows.Count > 0)
            {
                 
                for (int intinc = 0; intinc < intcnt; intinc++)
                 {
                    string AccName = dsnew.Tables[0].Rows[intinc]["particulars"].ToString();
                    string AccCode =dsnew.Tables[0].Rows[intinc]["acccode"].ToString();
                    string accmode = dsnew.Tables[0].Rows[intinc]["accounttype"].ToString();
                    double amount = Convert.ToDouble(dsnew.Tables[0].Rows[intinc]["amount"].ToString());
                    string AccYr = dsnew.Tables[0].Rows[intinc]["AccYear"].ToString();
                    sql = "Select FallsUnder,AccName,AccCode from Tbl_Account where AccName ='" + AccName + "' and Accyear='" + (AccYr) + "'";
                    DataSet dssch=new DataSet();
                    SqlDataAdapter da = new SqlDataAdapter();
                    da = new SqlDataAdapter(sql, con);
                    da.Fill(dssch, "tblacc");
                    if (dssch.Tables[0].Rows.Count > 0)
                    {

                        if ((dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Direct Expenses") || (dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Indirect Expenses") || (dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Trading Expenses") )
                        {
                        
                            if (countdr >= countcr) 
                            {
                                sql = "insert into tAcPL (slno,dbparticulars,dbamount,AccYear,acccode) values(" + countdr + ",'" + AccName + "'," + amount + ",'" + AccYr + "','" + AccCode + "')";
                                con.Open();
                                cmd = new SqlCommand(sql, con);
                                cmd.ExecuteNonQuery();
                                con.Close();
                                countdr = countdr + 1;
                            }
                            else  
                            {
                                sql = "update tAcPL set acccode='" + AccCode + "',dbparticulars='" + AccName + "',dbamount=" + amount + " where slno=" + countdr + "";
                                con.Open();
                                cmd = new SqlCommand(sql, con);
                                cmd.ExecuteNonQuery();
                                con.Close();
                                countdr = countdr + 1;
                            }
                         
                        }
                        else if ((dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Direct Incomes") || (dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Indirect Incomes") || (dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Trading Income"))
                        {
                            if (countdr <= countcr) 
                            {
                            sql = "insert into tAcPL (slno,crparticulars,cramount,AccYear,cracccode) values(" + countcr + ",'" + AccName + "'," + amount + ",'" + AccYr + "','" + AccCode + "')";
                            con.Open();
                            cmd = new SqlCommand(sql, con);
                            cmd.ExecuteNonQuery();
                            con.Close();
                            countcr = countcr + 1;
                            }
                            else
                            {
                                sql = "update tAcPL set cracccode='" + AccCode + "',crparticulars='" + AccName + "',cramount=" + amount + " where slno=" + countcr + "";
                                con.Open();
                                cmd = new SqlCommand(sql, con);
                                cmd.ExecuteNonQuery();
                                con.Close();
                                countcr = countcr + 1;
                            }
                            
                        }
                    }
                }
            }
            double temp=0;
            double temp1 = 0;
            double total = 0;
            sql = "select sum(cramount) cramt from tAcPL";
            DataSet ds=new DataSet();
            //SqlDataAdapter da1 = new SqlDataAdapter();
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(ds, "tblacc");
            temp = Convert.ToDouble(ds.Tables[0].Rows[0]["cramt"].ToString());

            sql = "select sum(dbamount) as dbamt from tAcPL";
         
            ds = new DataSet();
            //SqlDataAdapter da1 = new SqlDataAdapter();
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(ds, "tblacc");
            temp1 = Convert.ToDouble(ds.Tables[0].Rows[0]["dbamt"].ToString());
            total = temp - temp1;

            if (total > 0) 
            {
                if (countdr >= countcr) 
                {
                    sql = "Insert into tAcPL (slno,dbparticulars,dbamount,acccode) values(" + countdr + ",'Net Profit'," + total + ",'Net Profit')";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countdr = countdr + 1;
                }
                else
                {
                    sql = "Update tAcPL set acccode='Net Profit',dbparticulars='Net Profit',dbamount=" + total + " where slno=" + countdr + "";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countdr = countdr + 1;
                }
            }
            else
            {
                if (countdr <= countcr) 
                {
                    sql = "insert into tAcPL (slno,crparticulars,cramount,cracccode) values(" + countcr + ",'Net Loss'," + Math.Abs(total) + ",'Net Loss')";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countcr = countcr + 1;
                }
                else
                {
                    sql = "update tAcPL set cracccode='Net Loss',crparticulars='Net Loss',cramount=" + Math.Abs(total) + " where slno=" + countcr + "";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countcr = countcr + 1;
                }
            }

            String strFormula = "";
            //FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
            if (OptGroup.Checked == true)
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//profitloss.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
            else if (OptGroup.Checked == true)
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//profitloss.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
            else
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//profitloss.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }

        }
        public void tbforprofitandloss()
        {

            //string StrSql;
            string sql = "";
            sql = "delete from Tbl_TrailBalance";
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();
            DataTable SelectDtData2 = new DataTable();
            DataTable SelectDtData = new DataTable();
            string ACC = MdlAuto.StrAccYear;

            SelectDtData = BL.SelectAccountTrail("SelectDt", ACC);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    AccCode = SelectDtData.Rows[i]["AccCode"].ToString();
                    accmode = SelectDtData.Rows[i]["FlagCrDr"].ToString();
                    AccName = SelectDtData.Rows[i]["AccName"].ToString();
                    AccYr = SelectDtData.Rows[i]["AccYear"].ToString();
                    SchCategory = SelectDtData.Rows[i]["schcategory"].ToString();
                    //string a="aa cc"
                    //    a.to

                    if ((SchCategory == "Fixed Liabilities") || (SchCategory == "Current Liabilities") || (SchCategory == "Direct Incomes") || (SchCategory == "Indirect Incomes") || (SchCategory == "Trading Income"))
                    //if (SchCategory == "CURRENT LIABILITIES" || SchCategory == "FIXED LIABILITIES" || SchCategory == "DIRECT INCOMES" || SchCategory == "INDIRECT INCOMES" || SchCategory == "TRADING INCOME")
                    {
                        Callincome();
                        SelectDtData2 = BL.SelectCallInsert("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Total));
                    }
                    else if ((SchCategory == "Fixed Assets") || (SchCategory == "Current Assets") || (SchCategory == "Direct Expenses") || (SchCategory == "Indirect Expenses") || (SchCategory == "Trading Expenses") || (SchCategory == "Investments"))
                    //if (SchCategory == "CURRENT ASSETS" || SchCategory == "FIXED ASSETS" || SchCategory == "DIRECT EXPENSES" || SchCategory == "INDIRECT EXPENSES" || SchCategory == "TRADING EXPENSES")
                    {

                        CallcashBank();
                        SelectDtData2 = BL.SelectCallInsert("InsertCash", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Total));
                    }
                }
            }
        }

        public void TrailBalanceOpen()
        {

            //string StrSql;
            string sql = "";
            sql = "delete from Tbl_TrailBalanceOpen";
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();
            DataTable SelectDtData2 = new DataTable();
            DataTable SelectDtData = new DataTable();
            string ACC = MdlAuto.StrAccYear;

            SelectDtData = BL.SelectAccountTrail("SelectDt", ACC);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    AccCode = SelectDtData.Rows[i]["AccCode"].ToString();
                    accmode = SelectDtData.Rows[i]["FlagCrDr"].ToString();
                    AccName = SelectDtData.Rows[i]["AccName"].ToString();
                    AccYr = SelectDtData.Rows[i]["AccYear"].ToString();
                    OpenAccMode = SelectDtData.Rows[i]["OpenCrDr"].ToString();
                    SchCategory = SelectDtData.Rows[i]["schcategory"].ToString();

                    //if (AccName=="OFFICE FURNITURE")
                    //{
                    //    MessageBox.Show("AA");
                    //}
                    //string a="aa cc"
                    //    a.to

                    if ((SchCategory == "Fixed Liabilities") || (SchCategory == "Current Liabilities") || (SchCategory == "Direct Incomes") || (SchCategory == "Indirect Incomes") || (SchCategory == "Trading Income")||(SchCategory=="Capital Account")||(SchCategory=="Loans (Liability)")||(SchCategory=="Branch/Divisions")||(SchCategory=="Suspense A/C")||(SchCategory=="Sales Accounts"))
                    //if (SchCategory == "CURRENT LIABILITIES" || SchCategory == "FIXED LIABILITIES" || SchCategory == "DIRECT INCOMES" || SchCategory == "INDIRECT INCOMES" || SchCategory == "TRADING INCOME")
                    {
                        CallincomeOpen();
                        if (accmode != OpenAccMode.ToString().Substring(0, 1))
                        {
                            SelectDtData2 = BL.SelectCallInsertOpen("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, OpenAccMode.ToString().Substring(0, 1), Convert.ToString(Total));
                        }
                        else
                        {
                            SelectDtData2 = BL.SelectCallInsertOpen("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Total));
                        }
                    }
                    else if ((SchCategory == "Fixed Assets") || (SchCategory == "Current Assets") || (SchCategory == "Direct Expenses") || (SchCategory == "Indirect Expenses") || (SchCategory == "Trading Expenses") || (SchCategory == "Investments") || (SchCategory == "Purchase Accounts") || (SchCategory == "Misc.Expenses(ASSET)"))
                    //if (SchCategory == "CURRENT ASSETS" || SchCategory == "FIXED ASSETS" || SchCategory == "DIRECT EXPENSES" || SchCategory == "INDIRECT EXPENSES" || SchCategory == "TRADING EXPENSES")
                    {

                        CallcashBankOpen();
                        if (accmode != OpenAccMode.ToString().Substring(0, 1))
                        {
                            SelectDtData2 = BL.SelectCallInsertOpen("InsertCash", AccCode, AccName, MdlAuto.StrAccYear, OpenAccMode.ToString().Substring(0, 1), Convert.ToString(Total));
                        }
                        else
                        {
                            SelectDtData2 = BL.SelectCallInsertOpen("InsertCash", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Total));
                        }
                    }
                }
            }
            String strFormula = "";
            //FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
            if (OptGroup.Checked == true)
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//TrailBalanceGrpOP.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
            else if (OptSubGroup.Checked == true)
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//TrailBalanceSubGrpOP.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
            else
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//TrailBalanceLedgOP.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
        }
        public void CallincomeOpen()
        {
            temp = 0; temp1 = 0; temp2 = 0; Total = 0;

            DataTable SelectDtData = new DataTable();
            string ACC = MdlAuto.StrAccYear;
            //string FLAGCRDR = "";

            SelectDtData = BL.SelectCallcashBankOpen("Account", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"));
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {

                    if (SelectDtData.Rows[i]["OpenBal"].ToString() != "")
                    {
                        temp = Convert.ToDouble(SelectDtData.Rows[i]["OpenBal"].ToString());
                    }
                    else
                    {
                        temp = 0;
                    }
                    SelectDtData = BL.SelectCallcashBankOpen("GAcTransaction-DR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), "");

                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (SelectDtData.Rows[i]["amount"].ToString() != "")
                        {
                            temp1 = temp1 + ((SelectDtData.Rows[i]["amount"] == null) ? 0 : Convert.ToDouble(SelectDtData.Rows[i]["amount"].ToString()));
                        }

                    }
                    SelectDtData = BL.SelectCallcashBankOpen("GAcTransaction-CR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), "");

                    //StrSql = "Select sum(amount) from Tbl_GAcTransaction where crentry='" + AccCode + "' and VoucherDate >= '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "'   and Accyear='" + MdlAuto.StrAccYear + "'";
                    //TheReader = cmd.ExecuteReader();
                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (SelectDtData.Rows[i]["amount"].ToString() != "")
                        {
                            temp2 = temp2 + Convert.ToDouble(SelectDtData.Rows[i]["amount"].ToString());
                        }
                        else
                        {
                            temp2 = temp2 + 0;
                        }
                    }
                    Total = temp - temp1 + temp2;
                    //FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", AccCode);

                    //if (FLAGCRDR == "C")
                    //{
                    //    Total = temp1 - temp2 - temp;
                    //}
                    //else
                    //{
                    //    Total = temp + temp1 - temp2;
                    //}
                }
            }
        }

        public void CallcashBankOpen()
        {
            temp = 0; temp1 = 0; temp2 = 0; Total = 0;
            DataTable SelectDtData1 = new DataTable();
            string ACC = MdlAuto.StrAccYear;
            string FLAGCRDR = "";
            SelectDtData1 = BL.SelectCallcashBankOpen("Account", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"));
            if (SelectDtData1.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData1.Rows.Count; i++)
                {

                    if (SelectDtData1.Rows[i]["OpenBal"].ToString() != "")
                    {
                        temp = Convert.ToDouble(SelectDtData1.Rows[i]["OpenBal"].ToString());
                    }
                    else
                    {
                        temp = 0;
                    }

                    SelectDtData1 = BL.SelectCallcashBankOpen("GAcTransaction-DR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), "");

                    if (SelectDtData1.Rows.Count > 0)
                    {
                        if (SelectDtData1.Rows[i]["amount"].ToString() != "")
                        {
                            temp1 = temp1 + ((SelectDtData1.Rows[i]["amount"] == null) ? 0 : Convert.ToDouble(SelectDtData1.Rows[i]["amount"].ToString()));
                        }
                        else
                        {
                            temp1 = temp1 + 0;
                        }
                    }

                    SelectDtData1 = BL.SelectCallcashBankOpen("GAcTransaction-CR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), "");

                    //StrSql = "Select sum(amount) from Tbl_GAcTransaction where crentry='" + AccCode + "' and VoucherDate >= '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "'   and Accyear='" + MdlAuto.StrAccYear + "'";
                    //TheReader = cmd.ExecuteReader();
                    if (SelectDtData1.Rows.Count > 0)
                    {
                        if (SelectDtData1.Rows[i]["amount"].ToString() != "")
                        {
                            temp2 = temp2 + Convert.ToDouble(SelectDtData1.Rows[i]["amount"].ToString());
                        }
                        else
                        {
                            temp2 = temp2 + 0;
                        }
                    }
                    FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", AccCode);

                    Total = temp + temp1 - temp2;
                    //if (FLAGCRDR == "C")
                    //{
                    //    Total = temp1 - temp2 - temp;
                    //}
                    //else
                    //{
                    //    Total = temp + temp1 - temp2;
                    //}
                    //Total = temp + temp1 - temp2;

                }
            }
        }

        public void TrailBalance()
        {

            //string StrSql;
            string sql = "";
            sql = "delete from Tbl_TrailBalance";
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();
            DataTable SelectDtData2 = new DataTable();
            DataTable SelectDtData = new DataTable();
            string ACC = MdlAuto.StrAccYear;

            SelectDtData = BL.SelectAccountTrail("SelectDt", ACC);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    AccCode = SelectDtData.Rows[i]["AccCode"].ToString();
                    accmode = SelectDtData.Rows[i]["FlagCrDr"].ToString();
                    AccName = SelectDtData.Rows[i]["AccName"].ToString();
                    AccYr = SelectDtData.Rows[i]["AccYear"].ToString();
                    SchCategory = SelectDtData.Rows[i]["schcategory"].ToString();

                    //if (AccCode == "A00273")
                    //{
                    //    MessageBox.Show("AA");
                    //}
                    //string a="aa cc"
                    //    a.to
                    //if ((LedgerName == "Fixed Liabilities") || (LedgerName == "Current Liabilities") || (LedgerName == "Direct Incomes") || (LedgerName == "Indirect Incomes") || (LedgerName == "Trading Income") || (LedgerName == "Capital Account") || (LedgerName=="Sales Accounts")||(LedgerName=="Loans (Liability)")||(LedgerName=="Branch/Divisions")||(LedgerName=="Suspense A/C"))
                    //{
                    //    calincome();
                    //    transfertotable();
                    //}
                    //else if ((LedgerName == "Fixed Assets") || (LedgerName == "Current Assets") || (LedgerName == "Direct Expenses") || (LedgerName == "Indirect Expenses") || (LedgerName == "Trading Expenses")||(LedgerName=="Investments")||(LedgerName=="Purchase Accounts")||(LedgerName=="Misc.Expenses(ASSET)"))
                    //{

                   // if ((SchCategory == "Fixed Liabilities") || (SchCategory == "Current Liabilities") || (SchCategory == "Direct Incomes") || (SchCategory == "Indirect Incomes") || (SchCategory == "Trading Income") || (SchCategory == "Capital Account") || (SchCategory == "Sales Accounts") || (SchCategory == "Loans (Liability)") || (SchCategory == "Branch/Divisions") || (SchCategory == "Suspense A/C"))
                    if ((SchCategory == "Fixed Liabilities") || (SchCategory == "Current Liabilities") || (SchCategory == "Direct Incomes") || (SchCategory == "Indirect Incomes") || (SchCategory == "Trading Income")  || (SchCategory == "Capital Account") || (SchCategory == "Loans (Liability)") || (SchCategory == "Branch/Divisions") || (SchCategory == "Suspense A/C") || (SchCategory == "Sales Accounts"))
                    //if (SchCategory == "CURRENT LIABILITIES" || SchCategory == "FIXED LIABILITIES" || SchCategory == "DIRECT INCOMES" || SchCategory == "INDIRECT INCOMES" || SchCategory == "TRADING INCOME")
                    {
                        Callincome();
                        SelectDtData2 = BL.SelectCallInsert("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Math.Round(Total,2)));
                    }
                    else if ((SchCategory == "Fixed Assets") || (SchCategory == "Current Assets") || (SchCategory == "Direct Expenses") || (SchCategory == "Indirect Expenses") || (SchCategory == "Trading Expenses") || (SchCategory == "Investments") || (SchCategory == "Purchase Accounts") || (SchCategory == "Misc.Expenses(ASSET)"))
                    //else if ((SchCategory == "Fixed Assets") || (SchCategory == "Current Assets") || (SchCategory == "Direct Expenses") || (SchCategory == "Indirect Expenses") || (SchCategory == "Trading Expenses") || (SchCategory == "Investments") || (SchCategory == "Purchase Accounts") || (SchCategory == "Misc.Expenses(ASSET)"))
                    //if (SchCategory == "CURRENT ASSETS" || SchCategory == "FIXED ASSETS" || SchCategory == "DIRECT EXPENSES" || SchCategory == "INDIRECT EXPENSES" || SchCategory == "TRADING EXPENSES")
                    {

                        CallcashBank();
                        SelectDtData2 = BL.SelectCallInsert("InsertCash", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Math.Round(Total, 2)));
                    }
                    else
                    {
                        MessageBox.Show("AA");
                    }
                }
            }
            
            String strFormula = "";
            //FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
            if (OptGroup.Checked == true)
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//TrailBalanceGrp.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
            else if (OptSubGroup.Checked == true)
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//TrailBalanceSubGrp.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
            else
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//TrailBalanceLedg.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
        }
        public void Callincome()
        {
            temp = 0; temp1 = 0; temp2 = 0; Total = 0;

            DataTable SelectDtData = new DataTable();
            string ACC = MdlAuto.StrAccYear;
            string FLAGCRDR = "";
            string OpenCrdr = "";

            SelectDtData = BL.SelectCallcashBank("Account", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {

                    if (SelectDtData.Rows[i]["OpenBal"].ToString() != "")
                    {
                        temp = Convert.ToDouble(SelectDtData.Rows[i]["OpenBal"].ToString());
                    }
                    else
                    {
                        temp = 0;
                    }
                    SelectDtData = BL.SelectCallcashBank("GAcTransaction-DR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));

                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (SelectDtData.Rows[i]["amount"].ToString() != "")
                        {
                            temp1 = temp1 + ((SelectDtData.Rows[i]["amount"] == null) ? 0 : Convert.ToDouble(SelectDtData.Rows[i]["amount"].ToString()));
                        }

                    }
                    SelectDtData = BL.SelectCallcashBank("GAcTransaction-CR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));

                    //StrSql = "Select sum(amount) from Tbl_GAcTransaction where crentry='" + AccCode + "' and VoucherDate >= '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "'   and Accyear='" + MdlAuto.StrAccYear + "'";
                    //TheReader = cmd.ExecuteReader();
                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (SelectDtData.Rows[i]["amount"].ToString() != "")
                        {
                            temp2 = temp2 + Convert.ToDouble(SelectDtData.Rows[i]["amount"].ToString());
                        }
                        else
                        {
                            temp2 = temp2 + 0;
                        }
                    }

                    FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", AccCode);
                    OpenCrdr = SW.SWGet_Name("OpenCrDr", "Tbl_Account", "AccCode", AccCode);
                    if (FLAGCRDR != OpenCrdr.ToString().Substring(0, 1))
                    {
                        Total = temp2 - (temp + temp1);
                    }
                    else
                    {
                        Total = temp - temp1 + temp2;
                    }
                    //if (FLAGCRDR == "C")
                    //{
                    //    Total = temp1 - temp2 - temp;
                    //}
                    //else
                    //{
                    //    Total = temp + temp1 - temp2;
                    //}
                }
            }
        }

        public void CallcashBank()
        {
            temp = 0; temp1 = 0; temp2 = 0; Total = 0;
            DataTable SelectDtData1 = new DataTable();
            string ACC = MdlAuto.StrAccYear;
            string FLAGCRDR = "";
            SelectDtData1 = BL.SelectCallcashBank("Account", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));
            if (SelectDtData1.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData1.Rows.Count; i++)
                {

                    if (SelectDtData1.Rows[i]["OpenBal"].ToString() != "")
                    {
                        temp = Convert.ToDouble(SelectDtData1.Rows[i]["OpenBal"].ToString());
                    }
                    else
                    {
                        temp = 0;
                    }

                    SelectDtData1 = BL.SelectCallcashBank("GAcTransaction-DR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));

                    if (SelectDtData1.Rows.Count > 0)
                    {
                        if (SelectDtData1.Rows[i]["amount"].ToString() != "")
                        {
                            temp1 = temp1 + ((SelectDtData1.Rows[i]["amount"] == null) ? 0 : Convert.ToDouble(SelectDtData1.Rows[i]["amount"].ToString()));
                        }
                        else
                        {
                            temp1 = temp1 + 0;
                        }
                    }

                    SelectDtData1 = BL.SelectCallcashBank("GAcTransaction-CR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));

                    //StrSql = "Select sum(amount) from Tbl_GAcTransaction where crentry='" + AccCode + "' and VoucherDate >= '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "'   and Accyear='" + MdlAuto.StrAccYear + "'";
                    //TheReader = cmd.ExecuteReader();
                    if (SelectDtData1.Rows.Count > 0)
                    {
                        if (SelectDtData1.Rows[i]["amount"].ToString() != "")
                        {
                            temp2 = temp2 + Convert.ToDouble(SelectDtData1.Rows[i]["amount"].ToString());
                        }
                        else
                        {
                            temp2 = temp2 + 0;
                        }
                    }

                    string OpenCrDr = "";
                FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", AccCode);
                OpenCrDr = SW.SWGet_Name("OpenCrDr", "Tbl_Account", "AccCode", AccCode);
                    if (FLAGCRDR != OpenCrDr.ToString().Substring(0, 1))
                    {
                        Total = temp1 - (temp2 + temp);
                    }
                    else
                    {
                        Total = temp + temp1 - temp2;
                    }
                    //if (FLAGCRDR == "C")
                    //{
                    //    Total = temp1 - temp2 - temp;
                    //}
                    //else
                    //{
                    //    Total = temp + temp1 - temp2;
                    //}
                    //Total = temp + temp1 - temp2;

                }
            }

        }

        public void BalanceSheet()
        {
            //string strschCat="";
            //string strAcchead="";
            //string strAcchead1="";

            //Int64 debtors;
            //Int64 creditors;

            //tbforprofitandloss();
            bSheetprofitloss();
            string sql = "";
            sql = "delete from tAcBalSheet";
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();

            int countdr = 1;
            int countcr = 1;

            //  **** insertion of various Fixed Liabilities ****'

            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            sql = "select sum(amount) as Amt,a.AccName,a.FlagCrDr,a.acccode from Tbl_TrailBalance,Tbl_Account a where Tbl_TrailBalance.particulars=a.AccName and Tbl_TrailBalance.acccode=a.Acccode and  a.FallsUnder='Fixed Liabilities'  group by a.acccode,a.AccName,a.FlagCrDr";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            int intcnt = dsnew.Tables[0].Rows.Count;
            if (dsnew.Tables[0].Rows.Count > 0)
            {
                for (int intinc = 0; intinc < intcnt; intinc++)
                {
                    if (countdr >= countcr)
                    {
                        sql = "insert into tAcBalSheet (slno,dbparticulars,dbamount,acccode) values (" + countdr + ",'" + dsnew.Tables[0].Rows[intinc]["AccName"].ToString() + "'," + Convert.ToDouble(dsnew.Tables[0].Rows[intinc]["Amt"].ToString()) + ",'" + dsnew.Tables[0].Rows[intinc]["acccode"].ToString() + "')";
                        con.Open();
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        countdr = countdr + 1;
                    }
                    else
                    {
                        sql = "update tAcBalSheet set acccode='" + dsnew.Tables[0].Rows[intinc]["acccode"].ToString() + "',dbparticulars='" + dsnew.Tables[0].Rows[intinc]["AccName"].ToString() + "',dbamount=" + Convert.ToDouble(dsnew.Tables[0].Rows[intinc]["Amt"].ToString()) + " where slno=" + countdr + "";
                        con.Open();
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        countdr = countdr + 1;
                    }
                }
            }

            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            sql = "select sum(amount) as Amt,a.AccName,a.FlagCrDr,a.acccode from Tbl_TrailBalance,Tbl_Account a where Tbl_TrailBalance.particulars=a.AccName and Tbl_TrailBalance.acccode=a.Acccode and  a.FallsUnder='Current Liabilities'  group by a.acccode,a.AccName,a.FlagCrDr";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            intcnt = dsnew.Tables[0].Rows.Count;
            if (dsnew.Tables[0].Rows.Count > 0)
            {
                for (int intinc = 0; intinc < intcnt; intinc++)
                {
                    if (countdr >= countcr)
                    {
                        sql = "insert into tAcBalSheet (slno,dbparticulars,dbamount,acccode) values (" + countdr + ",'" + dsnew.Tables[0].Rows[intinc]["AccName"].ToString() + "'," + Convert.ToDouble(dsnew.Tables[0].Rows[intinc]["Amt"].ToString()) + ",'" + dsnew.Tables[0].Rows[intinc]["acccode"].ToString() + "')";
                        con.Open();
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        countdr = countdr + 1;
                    }
                    else
                    {
                        sql = "update tAcBalSheet set acccode='" + dsnew.Tables[0].Rows[intinc]["acccode"].ToString() + "',dbparticulars='" + dsnew.Tables[0].Rows[intinc]["AccName"].ToString() + "',dbamount=" + Convert.ToDouble(dsnew.Tables[0].Rows[intinc]["Amt"].ToString()) + " where slno=" + countdr + "";
                        con.Open();
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        countdr = countdr + 1;
                    }
                }
            }

            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            sql = "select sum(amount) as Amt,a.AccName,a.FlagCrDr,a.acccode from Tbl_TrailBalance,Tbl_Account a where Tbl_TrailBalance.particulars=a.AccName and Tbl_TrailBalance.acccode=a.Acccode and  a.FallsUnder='Fixed Assets'  group by a.acccode,a.AccName,a.FlagCrDr";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            intcnt = dsnew.Tables[0].Rows.Count;
            if (dsnew.Tables[0].Rows.Count > 0)
            {
                for (int intinc = 0; intinc < intcnt; intinc++)
                {
                    if (countdr <= countcr)
                    {
                        sql = "insert into tAcBalSheet (slno,crparticulars,cramount,cracccode) values (" + countdr + ",'" + dsnew.Tables[0].Rows[intinc]["AccName"].ToString() + "'," + Convert.ToDouble(dsnew.Tables[0].Rows[intinc]["Amt"].ToString()) + ",'" + dsnew.Tables[0].Rows[intinc]["acccode"].ToString() + "')";
                        con.Open();
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        countdr = countdr + 1;
                    }
                    else
                    {
                        sql = "update tAcBalSheet set cracccode='" + dsnew.Tables[0].Rows[intinc]["acccode"].ToString() + "',crparticulars='" + dsnew.Tables[0].Rows[intinc]["AccName"].ToString() + "',cramount=" + Convert.ToDouble(dsnew.Tables[0].Rows[intinc]["Amt"].ToString()) + " where slno=" + countdr + "";
                        con.Open();
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        countcr = countcr + 1;
                    }
                }
            }
            dsnew = new DataSet();
            da1 = new SqlDataAdapter();
            sql = "select sum(amount) as Amt,a.AccName,a.FlagCrDr,a.acccode from Tbl_TrailBalance,Tbl_Account a where Tbl_TrailBalance.particulars=a.AccName and Tbl_TrailBalance.acccode=a.Acccode and  a.FallsUnder='Current Assets'  group by a.acccode,a.AccName,a.FlagCrDr";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            intcnt = dsnew.Tables[0].Rows.Count;
            if (dsnew.Tables[0].Rows.Count > 0)
            {
                for (int intinc = 0; intinc < intcnt; intinc++)
                {
                    if (countdr <= countcr)
                    {
                        sql = "insert into tAcBalSheet (slno,crparticulars,cramount,cracccode) values (" + countdr + ",'" + dsnew.Tables[0].Rows[intinc]["AccName"].ToString() + "'," + Convert.ToDouble(dsnew.Tables[0].Rows[intinc]["Amt"].ToString()) + ",'" + dsnew.Tables[0].Rows[intinc]["acccode"].ToString() + "')";
                        con.Open();
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        countcr = countcr + 1;
                    }
                    else
                    {
                        sql = "update tAcBalSheet set cracccode='" + dsnew.Tables[0].Rows[intinc]["acccode"].ToString() + "',crparticulars='" + dsnew.Tables[0].Rows[intinc]["AccName"].ToString() + "',cramount=" + Convert.ToDouble(dsnew.Tables[0].Rows[intinc]["Amt"].ToString()) + " where slno=" + countdr + "";
                        con.Open();
                        cmd = new SqlCommand(sql, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
                        countcr = countcr + 1;
                    }
                }
            }
            //'  **** transferring the netprofit from p&l to b/s  **** '
            double dramount = 0;
            double CrAmount = 0;
            double ReservAmt = 0;
            sql = "select dbamount from tAcPL where dbparticulars='Net Profit'";
            DataSet ds = new DataSet();
            //SqlDataAdapter da1 = new SqlDataAdapter();
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(ds, "tblacc");
            if (ds.Tables[0].Rows.Count > 0)
            {
                CrAmount = Convert.ToDouble(ds.Tables[0].Rows[0]["dbamount"].ToString());
            }

            sql = "select cramount from tAcPL where crparticulars='Net Loss'";

            ds = new DataSet();
            //SqlDataAdapter da1 = new SqlDataAdapter();
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(ds, "tblacc");
            if (ds.Tables[0].Rows.Count > 0)
            {
                dramount = Convert.ToDouble(ds.Tables[0].Rows[0]["cramount"].ToString());
            }
            sql = "select cramount from tAcBalSheet where crparticulars='Reserve & Surplus'";

            ds = new DataSet();
            //SqlDataAdapter da1 = new SqlDataAdapter();
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(ds, "tblacc");
            if (ds.Tables[0].Rows.Count > 0)
            {
                ReservAmt = Convert.ToDouble(ds.Tables[0].Rows[0]["cramount"].ToString());
            }
            CrAmount = CrAmount - ReservAmt;

            if (CrAmount > 0)
            {
                if (countdr >= countcr)
                {
                    sql = "insert into tAcBalSheet (slno,dbparticulars,dbamount) values (" + countdr + ",'Profit for the Year'," + CrAmount + ")";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countdr = countdr + 1;
                }
                else
                {
                    sql = "update tAcBalSheet set  cramount=0 where crparticulars='Reserve & Surplus'";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();

                    sql = "update tAcBalSheet set dbparticulars='Profit for the Year',dbamount=" + CrAmount + " where slno=" + countdr + "";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countdr = countdr + 1;
                }

            }
            else if (dramount > 0)
            {
                if (countdr <= countcr)
                {
                    sql = "insert into tAcBalSheet (slno,crparticulars,cramount) values (" + countcr + ",'Loss for the Year'," + dramount + ")";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countcr = countcr + 1;
                }
                else
                {
                    sql = "update tAcBalSheet set crparticulars='Loss for the Year', cramount=" + dramount + " where slno=" + countcr + "";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countcr = countcr + 1;
                }
            }

            String strFormula = "";
            //FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
            if (OptGroup.Checked == true)
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//bsheet.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
            else if (OptGroup.Checked == true)
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//bsheet.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
            else
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//bsheet.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }

        }
        public void bSheetprofitloss()
        {
            tbforprofitandloss();
            string sql = "";
            sql = "delete from tAcPL";
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();

            int countdr = 1;
            int countcr = 1;
            DataSet dsnew = new DataSet();
            SqlDataAdapter da1 = new SqlDataAdapter();
            sql = "select particulars,accounttype,amount,AccYear,acccode from Tbl_TrailBalance where acccode in (select Acccode from Tbl_Account where FallsUnder='Direct Expenses' or FallsUnder='Direct Incomes' or FallsUnder='Indirect Incomes' or FallsUnder='Trading Income' or FallsUnder='Indirect Expenses' or FallsUnder='Trading Expenses') group by acccode,accounttype,particulars,amount,AccYear";
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(dsnew, "Tbl_Account");
            int intcnt = dsnew.Tables[0].Rows.Count;
            if (dsnew.Tables[0].Rows.Count > 0)
            {

                for (int intinc = 0; intinc < intcnt; intinc++)
                {
                    string AccName = dsnew.Tables[0].Rows[intinc]["particulars"].ToString();
                    string AccCode = dsnew.Tables[0].Rows[intinc]["acccode"].ToString();
                    string accmode = dsnew.Tables[0].Rows[intinc]["accounttype"].ToString();
                    double amount = Convert.ToDouble(dsnew.Tables[0].Rows[intinc]["amount"].ToString());
                    string AccYr = dsnew.Tables[0].Rows[intinc]["AccYear"].ToString();
                    sql = "Select FallsUnder,AccName,AccCode from Tbl_Account where AccName ='" + AccName + "' and Accyear='" + (AccYr) + "'";
                    DataSet dssch = new DataSet();
                    SqlDataAdapter da = new SqlDataAdapter();
                    da = new SqlDataAdapter(sql, con);
                    da.Fill(dssch, "tblacc");
                    if (dssch.Tables[0].Rows.Count > 0)
                    {

                        if ((dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Direct Expenses") || (dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Indirect Expenses") || (dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Trading Expenses"))
                        {

                            if (countdr >= countcr)
                            {
                                sql = "insert into tAcPL (slno,dbparticulars,dbamount,AccYear,acccode) values(" + countdr + ",'" + AccName + "'," + amount + ",'" + AccYr + "','" + AccCode + "')";
                                con.Open();
                                cmd = new SqlCommand(sql, con);
                                cmd.ExecuteNonQuery();
                                con.Close();
                                countdr = countdr + 1;
                            }
                            else
                            {
                                sql = "update tAcPL set acccode='" + AccCode + "',dbparticulars='" + AccName + "',dbamount=" + amount + " where slno=" + countdr + "";
                                con.Open();
                                cmd = new SqlCommand(sql, con);
                                cmd.ExecuteNonQuery();
                                con.Close();
                                countdr = countdr + 1;
                            }

                        }
                        else if ((dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Direct Incomes") || (dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Indirect Incomes") || (dssch.Tables[0].Rows[0]["FallsUnder"].ToString() == "Trading Income"))
                        {
                            if (countdr <= countcr)
                            {
                                sql = "insert into tAcPL (slno,crparticulars,cramount,AccYear,cracccode) values(" + countcr + ",'" + AccName + "'," + amount + ",'" + AccYr + "','" + AccCode + "')";
                                con.Open();
                                cmd = new SqlCommand(sql, con);
                                cmd.ExecuteNonQuery();
                                con.Close();
                                countcr = countcr + 1;
                            }
                            else
                            {
                                sql = "update tAcPL set cracccode='" + AccCode + "',crparticulars='" + AccName + "',cramount=" + amount + " where slno=" + countcr + "";
                                con.Open();
                                cmd = new SqlCommand(sql, con);
                                cmd.ExecuteNonQuery();
                                con.Close();
                                countcr = countcr + 1;
                            }

                        }
                    }
                }
            }
            double temp = 0;
            double temp1 = 0;
            double total = 0;
            sql = "select sum(cramount) cramt from tAcPL";
            DataSet ds = new DataSet();
            //SqlDataAdapter da1 = new SqlDataAdapter();
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(ds, "tblacc");
            temp = Convert.ToDouble(ds.Tables[0].Rows[0]["cramt"].ToString());

            sql = "select sum(dbamount) as dbamt from tAcPL";

            ds = new DataSet();
            //SqlDataAdapter da1 = new SqlDataAdapter();
            da1 = new SqlDataAdapter(sql, con);
            da1.Fill(ds, "tblacc");
            temp1 = Convert.ToDouble(ds.Tables[0].Rows[0]["dbamt"].ToString());
            total = temp - temp1;

            if (total > 0)
            {
                if (countdr >= countcr)
                {
                    sql = "Insert into tAcPL (slno,dbparticulars,dbamount,acccode) values(" + countdr + ",'Net Profit'," + total + ",'Net Profit')";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countdr = countdr + 1;
                }
                else
                {
                    sql = "Update tAcPL set acccode='Net Profit',dbparticulars='Net Profit',dbamount=" + total + " where slno=" + countdr + "";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countdr = countdr + 1;
                }
            }
            else
            {
                if (countdr <= countcr)
                {
                    sql = "insert into tAcPL (slno,crparticulars,cramount,cracccode) values(" + countcr + ",'Net Loss'," + Math.Abs(total) + ",'Net Loss')";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countcr = countcr + 1;
                }
                else
                {
                    sql = "update tAcPL set cracccode='Net Loss',crparticulars='Net Loss',cramount=" + Math.Abs(total) + " where slno=" + countcr + "";
                    con.Open();
                    cmd = new SqlCommand(sql, con);
                    cmd.ExecuteNonQuery();
                    con.Close();
                    countcr = countcr + 1;
                }
            }
        }

        private void TxtWeekNo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtWeekNo.Text != "")
            //    {
            //        if (Convert.ToDouble(TxtWeekNo.Text) > 53)
            //        {
            //            MessageBox.Show("Invaild Week No", CompanyName);
            //            TxtWeekNo.Clear();
            //        }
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

        private void TxtWeekNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                strOptBase = 3;
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    strOptBase = 3;
                    Callsearch();
                    FrmView FrmV = new FrmView(this, "REPORT");
                    FrmV.Show(this);
                }
                {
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

        private void TxtWeekNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                strOptBase = 3;
                Callsearch();
                FrmView FrmV = new FrmView(this, "REPORT");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWeekNo_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtWeekNo, lblOptionF1, 0);
        }

        private void TxtWeekNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                strOptBase = 3;
                if ((int)e.KeyCode == (int)Keys.F1)
                {
                    Callsearch();
                    FrmView FrmV = new FrmView(this, "REPORT");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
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

        private void TxtWeekNo_Leave(object sender, EventArgs e)
        {
            lblOptionF1.Visible = false;
        }

        private void ChkCumulative_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.StrReportVar == "RptEmployeeWorkedDet")
                {
                    if (ChkCumulative.Checked == true)
                    {
                        MdlAuto.StrRptName = "Reports//EmployeeWorkedDetCum.rpt";
                        MdlAuto.StrRptName1 = "Reports//EmployeeWorkedDetCum.rpt";
                    }
                    else
                    {
                        MdlAuto.StrRptName = "Reports//EmployeeWorkedDet.rpt";
                        MdlAuto.StrRptName1 = "Reports//EmployeeWorkedDet.rpt";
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

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.StrReportVar == "OTClaim" || MdlAuto.StrReportVar == "LateCountLOP" || MdlAuto.StrReportVar == "LOPDetails" || MdlAuto.StrReportVar == "OTClaimEmp" || MdlAuto.StrReportVar == "OTPermission")
                {
                    String Month=CmbMonth.Text;
                    switch (Month)
                    {
                        case "Jan":
                            MonthNo = 1;
                            break;
                        case "Feb":
                            MonthNo = 2;
                            break;
                        case "Mar":
                            MonthNo = 3;
                            break;
                        case "Apr":
                            MonthNo = 4;
                            break;
                        case "May":
                            MonthNo=5;
                            break;
                        case "Jun":
                            MonthNo = 6;
                            break;
                        case "Jul":
                            MonthNo = 7;
                            break;
                        case "Aug":
                            MonthNo = 8;
                            break;
                        case "Sep":
                            MonthNo = 9;
                            break;
                        case "Oct":
                            MonthNo = 10;
                            break;
                        case "Nov":
                            MonthNo = 11;
                            break;
                        case "Dec":
                            MonthNo = 12;
                            break;
                    }
                    String Year="";
                    if (MonthNo == 1)
                    {
                        MonthNo = 13;
                        Year = (Convert.ToInt16(TxtYear.Text) - 1).ToString();
                    }
                    else
                    {
                        Year = TxtYear.Text;
                    }
                    txtdtfrom.Text = "26/" + (MonthNo - 1) + "/" + Year + "";
                    if (MonthNo == 13)
                    {
                        MonthNo = 1;
                    }
                    txtdtto.Text = "25/" + (MonthNo) + "/" + TxtYear.Text + "";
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

        private void txtdtto_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.StrReportVar == "LeaveRegister")
                {
                    if (txtdtfrom.Text.Length == 10 && txtdtto.Text.Length == 10)
                    {
                        string qry2 = "";
                        con = SW.SwotConnection();
                        con.Open();
                        qry2 = "USPI_LeaveRegister 'Between Date','" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MMM/yyyy") + "','" + Convert.ToDateTime(txtdtto.Text).ToString("dd/MMM/yyyy") + "'";
                        cmd = new SqlCommand(qry2, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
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

        private void txtdtfrom_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.StrReportVar == "LeaveRegister")
                {
                    if (txtdtfrom.Text.Length == 10 && txtdtto.Text.Length == 10)
                    {
                        string qry2 = "";
                        con = SW.SwotConnection();
                        con.Open();
                        qry2 = "USPI_LeaveRegister 'Between Date','" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MMM/yyyy") + "','" + Convert.ToDateTime(txtdtto.Text).ToString("dd/MMM/yyyy") + "'";
                        cmd = new SqlCommand(qry2, con);
                        cmd.ExecuteNonQuery();
                        con.Close();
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

        private void btnChequePrint_Click(object sender, EventArgs e)
        {
            string strFormula = "";
            StrRptDest = "ChequePrint";
             if (ValidateThis())
             {
                
                 if (MdlAuto.StrReportVar == "RptSuppPay")
                 {
                     if (OptAll.Checked == true)
                     {
                         FrmRptView frmrep = new FrmRptView("Reports//SupPaySBIChq.rpt", "", "all", "", "", 0, "");
                         frmrep.Show();
                     }
                     else if (OptParticular.Checked == true)
                     {
                         strFormula = ("({Tbl_SupplierPaymentHt.PaymentNo} = '") + txtOption.Text + "')";
                         FrmRptView frmrep = new FrmRptView("Reports//SupPaySBIChq.rpt", strFormula, "Bt", "", "", 0, "");
                         frmrep.Show();
                     }
                     else if (OptBetweenDates.Checked == true)
                     {
                         DateTime stdate = Convert.ToDateTime(txtdtfrom.Text);
                         DateTime enddate = Convert.ToDateTime(txtdtto.Text);
                         strFormula = "({Tbl_SupplierPaymentHt.PaymentDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_SupplierPaymentHt.PaymentDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";

                         
                         if (txtOption.Text != "")
                         {
                             strFormula = strFormula + "and" + ("({Tbl_SupplierPaymentHt.PaymentNo} = '") + txtOption.Text + "')";
                         }
                         FrmRptView frmrep = new FrmRptView("Reports//SupPaySBIChq.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                         frmrep.Show();
                     }
                 }
                 else if (MdlAuto.StrReportVar == "RptBankPay")
                 {
                     if (OptAll.Checked == true)
                     {
                         FrmRptView frmrep = new FrmRptView("Reports//bankaySBIChq.rpt", "", "all", "", "", 0, "");
                         frmrep.Show();
                     }
                     else if (OptParticular.Checked == true)
                     {
                         strFormula = ("({Tbl_BankPaymentHt.VoucherNo} = '") + txtOption.Text + "')";
                         FrmRptView frmrep = new FrmRptView("Reports//bankaySBIChq.rpt", strFormula, "Bt", "", "", 0, "");
                         frmrep.Show();
                     }
                     else if (OptBetweenDates.Checked == true)
                     {
                         DateTime stdate = Convert.ToDateTime(txtdtfrom.Text);
                         DateTime enddate = Convert.ToDateTime(txtdtto.Text);
                         strFormula = "({Tbl_BankPaymentHt.VoucherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_BankPaymentHt.VoucherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";


                         if (txtOption.Text != "")
                         {
                             strFormula = strFormula + "and" + ("({Tbl_BankPaymentHt.VoucherNo} = '") + txtOption.Text + "')";
                         }
                         FrmRptView frmrep = new FrmRptView("Reports//bankaySBIChq.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                         frmrep.Show();
                     }
                 }
                 else if (MdlAuto.StrReportVar == "RptContra")
                 {
                     if (OptAll.Checked == true)
                     {
                         FrmRptView frmrep = new FrmRptView("Reports//ContraSBIChq.rpt", "", "all", "", "", 0, "");
                         frmrep.Show();
                     }
                     else if (OptParticular.Checked == true)
                     {
                         strFormula = ("({Tbl_ContraEntry.VoucherNo} = '") + txtOption.Text + "')";
                         FrmRptView frmrep = new FrmRptView("Reports//ContraSBIChq.rpt", strFormula, "Bt", "", "", 0, "");
                         frmrep.Show();
                     }
                     else if (OptBetweenDates.Checked == true)
                     {
                         DateTime stdate = Convert.ToDateTime(txtdtfrom.Text);
                         DateTime enddate = Convert.ToDateTime(txtdtto.Text);
                         strFormula = "({Tbl_ContraEntry.VoucherDate}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ContraEntry.VoucherDate}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";


                         if (txtOption.Text != "")
                         {
                             strFormula = strFormula + "and" + ("({Tbl_ContraEntry.VoucherNo} = '") + txtOption.Text + "')";
                         }
                         FrmRptView frmrep = new FrmRptView("Reports//ContraSBIChq.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                         frmrep.Show();
                     }
                 }                
             }                      
        }

        public void TrailBalance1()
        {
            //string StrSql;
            string sql = "";
            sql = "delete from Tbl_TrailBalance1";
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand(sql, con);
            cmd.ExecuteNonQuery();
            con.Close();

            //sql = "delete from Tbl_TrailBalance";
            //con = SW.SwotConnection();
            //con.Open();
            //cmd = new SqlCommand(sql, con);
            //cmd.ExecuteNonQuery();
            //con.Close();

            DataTable SelectDtData2 = new DataTable();
            DataTable SelectDtData = new DataTable();
            string ACC = MdlAuto.StrAccYear;

            SelectDtData = BL.SelectAccountTrail("SelectDt", ACC);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    AccCode = SelectDtData.Rows[i]["AccCode"].ToString();
                    accmode = SelectDtData.Rows[i]["FlagCrDr"].ToString();
                    AccName = SelectDtData.Rows[i]["AccName"].ToString();
                    AccYr = SelectDtData.Rows[i]["AccYear"].ToString();
                    SchCategory = SelectDtData.Rows[i]["schcategory"].ToString();

                    if ((SchCategory == "Fixed Liabilities") || (SchCategory == "Current Liabilities") || (SchCategory == "Direct Incomes") || (SchCategory == "Indirect Incomes") || (SchCategory == "Trading Income"))
                    //if (SchCategory == "CURRENT LIABILITIES" || SchCategory == "FIXED LIABILITIES" || SchCategory == "DIRECT INCOMES" || SchCategory == "INDIRECT INCOMES" || SchCategory == "TRADING INCOME")
                    {
                        //Callincome();
                        //SelectDtData2 = BL.SelectCallInsert("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Total));
                        CallincomePrevious();
                        SelectDtData2 = BL.SelectCallInsertPrevious("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(CTotal), Convert.ToString(Total));
                    }
                    else if ((SchCategory == "Fixed Assets") || (SchCategory == "Current Assets") || (SchCategory == "Direct Expenses") || (SchCategory == "Indirect Expenses") || (SchCategory == "Investments") || (SchCategory == "Trading Expenses"))
                    //if (SchCategory == "CURRENT ASSETS" || SchCategory == "FIXED ASSETS" || SchCategory == "DIRECT EXPENSES" || SchCategory == "INDIRECT EXPENSES" || SchCategory == "TRADING EXPENSES")
                    {
                        //CallcashBank();
                        //SelectDtData2 = BL.SelectCallInsert("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Total));
                        CallcashBankPrevious();
                        SelectDtData2 = BL.SelectCallInsertPrevious("InsertCash", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(CTotal), Convert.ToString(Total));
                    }
                }
            }
            String strFormula = "";
            //FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
            if (OptGroup.Checked == true)
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//TrailBalanceGrp.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
            else if (OptSubGroup.Checked == true)
            {
                FrmRptView FrmRptView = new FrmRptView("Reports//TrailBalanceSubGrp.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
            else
            {
                //FrmRptView FrmRptView = new FrmRptView("Reports//TrailBalanceLedg.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView FrmRptView = new FrmRptView("Reports//TrailBalanceLedg1.rpt", strFormula, "Bt", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"), MdlAuto.intOptBet, "");
                FrmRptView.Show();
            }
        }
        public void CallcashBankPrevious()
        {
            temp = 0; temp1 = 0; temp2 = 0; Total = 0;

            Ctemp = 0; Ctemp1 = 0; Ctemp2 = 0; CTotal = 0;

            DataTable SelectDtData1 = new DataTable();
            string ACC = MdlAuto.StrAccYear;
            string FLAGCRDR = "";
            string OpenCrDr = "";
            string year;
            string previousmonth = Convert.ToDateTime(txtdtfrom.Text).ToString("MM");
            int ipreviousmonth = Convert.ToInt16(previousmonth) - 1;
            year = Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy");
            int days = DateTime.DaysInMonth(Convert.ToInt16(year), Convert.ToInt16(ipreviousmonth));
            string fromdate, todate;
            fromdate = "01/04/" + SW.STGenAccYear().ToString().Substring(0,4);
            todate = Convert.ToString(days) + "/" + Convert.ToString(string.Format("{0:D2}", ipreviousmonth)) + "/" + year;

            SelectDtData1 = BL.SelectCallcashBank("Account", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(fromdate).ToString("MM/dd/yyyy"), Convert.ToDateTime(todate).ToString("MM/dd/yyyy"));
            if (SelectDtData1.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData1.Rows.Count; i++)
                {

                    if (SelectDtData1.Rows[i]["OpenBal"].ToString() != "")
                    {
                        temp = Convert.ToDouble(SelectDtData1.Rows[i]["OpenBal"].ToString());
                    }
                    else
                    {
                        temp = 0;
                    }

                    SelectDtData1 = BL.SelectCallcashBank("GAcTransaction-DR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(fromdate).ToString("MM/dd/yyyy"), Convert.ToDateTime(todate).ToString("MM/dd/yyyy"));

                    if (SelectDtData1.Rows.Count > 0)
                    {
                        if (SelectDtData1.Rows[i]["amount"].ToString() != "")
                        {
                            temp1 = temp1 + ((SelectDtData1.Rows[i]["amount"] == null) ? 0 : Convert.ToDouble(SelectDtData1.Rows[i]["amount"].ToString()));
                        }
                        else
                        {
                            temp1 = temp1 + 0;
                        }
                    }

                    SelectDtData1 = BL.SelectCallcashBank("GAcTransaction-CR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(fromdate).ToString("MM/dd/yyyy"), Convert.ToDateTime(todate).ToString("MM/dd/yyyy"));

                    //StrSql = "Select sum(amount) from Tbl_GAcTransaction where crentry='" + AccCode + "' and VoucherDate >= '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "'   and Accyear='" + MdlAuto.StrAccYear + "'";
                    //TheReader = cmd.ExecuteReader();
                    if (SelectDtData1.Rows.Count > 0)
                    {
                        if (SelectDtData1.Rows[i]["amount"].ToString() != "")
                        {
                            temp2 = temp2 + Convert.ToDouble(SelectDtData1.Rows[i]["amount"].ToString());
                        }
                        else
                        {
                            temp2 = temp2 + 0;
                        }
                    }
                    FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", AccCode);

                    FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", AccCode);
                    OpenCrDr = SW.SWGet_Name("OpenCrDr", "Tbl_Account", "AccCode", AccCode);
                    if (FLAGCRDR != OpenCrDr.ToString().Substring(0, 1))
                    {
                        Total = temp - temp1 + temp2;
                    }
                    else
                    {
                        Total = temp + temp1 - temp2;
                    }
                    //Total = temp + temp1 - temp2;
                    //if (FLAGCRDR == "C")
                    //{
                    //    Total = temp1 - temp2 - temp;
                    //}
                    //else
                    //{
                    //    Total = temp + temp1 - temp2;
                    //}
                    //Total = temp + temp1 - temp2;

                }
            }

            //Current

            SelectDtData1 = BL.SelectCallcashBank("Account", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));
            if (SelectDtData1.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData1.Rows.Count; i++)
                {

                    //if (SelectDtData1.Rows[i]["OpenBal"].ToString() != "")
                    //{
                    //    Ctemp = Convert.ToDouble(SelectDtData1.Rows[i]["OpenBal"].ToString());
                    //}
                    //else
                    //{
                    //    Ctemp = 0;
                    //}

                    SelectDtData1 = BL.SelectCallcashBank("GAcTransaction-DR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));

                    if (SelectDtData1.Rows.Count > 0)
                    {
                        if (SelectDtData1.Rows[i]["amount"].ToString() != "")
                        {
                            Ctemp1 = Ctemp1 + ((SelectDtData1.Rows[i]["amount"] == null) ? 0 : Convert.ToDouble(SelectDtData1.Rows[i]["amount"].ToString()));
                        }
                        else
                        {
                            Ctemp1 = Ctemp1 + 0;
                        }
                    }

                    SelectDtData1 = BL.SelectCallcashBank("GAcTransaction-CR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));

                    //StrSql = "Select sum(amount) from Tbl_GAcTransaction where crentry='" + AccCode + "' and VoucherDate >= '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "'   and Accyear='" + MdlAuto.StrAccYear + "'";
                    //TheReader = cmd.ExecuteReader();
                    if (SelectDtData1.Rows.Count > 0)
                    {
                        if (SelectDtData1.Rows[i]["amount"].ToString() != "")
                        {
                            Ctemp2 = Ctemp2 + Convert.ToDouble(SelectDtData1.Rows[i]["amount"].ToString());
                        }
                        else
                        {
                            Ctemp2 = Ctemp2 + 0;
                        }
                    }
                    FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", AccCode);

                    CTotal = Ctemp + Ctemp1 - Ctemp2;
                    //if (FLAGCRDR == "C")
                    //{
                    //    Total = temp1 - temp2 - temp;
                    //}
                    //else
                    //{
                    //    Total = temp + temp1 - temp2;
                    //}
                    //Total = temp + temp1 - temp2;

                }
            }
        }


        public void CallincomePrevious()
        {
            temp = 0; temp1 = 0; temp2 = 0; Total = 0;

            Ctemp=0; Ctemp1=0; Ctemp2=0; CTotal=0;

            DataTable SelectDtData = new DataTable();
            string ACC = MdlAuto.StrAccYear;
            string FLAGCRDR = "";
            string OpenCrdr = "";
            string year;
            string previousmonth = Convert.ToDateTime(txtdtfrom.Text).ToString("MM");
            int ipreviousmonth = Convert.ToInt16(previousmonth) - 1;
            year = Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy");
            int days = DateTime.DaysInMonth(Convert.ToInt16(year), Convert.ToInt16(ipreviousmonth));
            string fromdate, todate;
            fromdate = "01/04/" + SW.STGenAccYear().ToString().Substring(0, 4);
            todate = Convert.ToString(days) + "/" + Convert.ToString(string.Format("{0:D2}", ipreviousmonth)) + "/" + year;
            SelectDtData = BL.SelectCallcashBank("Account", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(fromdate).ToString("MM/dd/yyyy"), Convert.ToDateTime(todate).ToString("MM/dd/yyyy"));
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {

                    if (SelectDtData.Rows[i]["OpenBal"].ToString() != "")
                    {
                        temp = Convert.ToDouble(SelectDtData.Rows[i]["OpenBal"].ToString());
                    }
                    else
                    {
                        temp = 0;
                    }
                    SelectDtData = BL.SelectCallcashBank("GAcTransaction-DR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(fromdate).ToString("MM/dd/yyyy"), Convert.ToDateTime(todate).ToString("MM/dd/yyyy"));

                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (SelectDtData.Rows[i]["amount"].ToString() != "")
                        {
                            temp1 = temp1 + ((SelectDtData.Rows[i]["amount"] == null) ? 0 : Convert.ToDouble(SelectDtData.Rows[i]["amount"].ToString()));
                        }

                    }
                    SelectDtData = BL.SelectCallcashBank("GAcTransaction-CR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(fromdate).ToString("MM/dd/yyyy"), Convert.ToDateTime(todate).ToString("MM/dd/yyyy"));

                    //StrSql = "Select sum(amount) from Tbl_GAcTransaction where crentry='" + AccCode + "' and VoucherDate >= '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "'   and Accyear='" + MdlAuto.StrAccYear + "'";
                    //TheReader = cmd.ExecuteReader();
                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (SelectDtData.Rows[i]["amount"].ToString() != "")
                        {
                            temp2 = temp2 + Convert.ToDouble(SelectDtData.Rows[i]["amount"].ToString());
                        }
                        else
                        {
                            temp2 = temp2 + 0;
                        }
                    }
                    FLAGCRDR = SW.SWGet_Name("FlagCrDr", "Tbl_Account", "AccCode", AccCode);
                    OpenCrdr = SW.SWGet_Name("OpenCrDr", "Tbl_Account", "AccCode", AccCode);
                    if (FLAGCRDR != OpenCrdr.ToString().Substring(0, 1))
                    {
                        Total = temp2 - (temp + temp1);
                    }
                    else
                    {
                        Total = temp - temp1 + temp2;
                    }
                    //Total = temp - temp1 + temp2;

                }
            }

            //Current


            SelectDtData = BL.SelectCallcashBank("Account", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {

                    //if (SelectDtData.Rows[i]["OpenBal"].ToString() != "")
                    //{
                    //    Ctemp = Convert.ToDouble(SelectDtData.Rows[i]["OpenBal"].ToString());
                    //}
                    //else
                    //{
                    //    Ctemp = 0;
                    //}
                    SelectDtData = BL.SelectCallcashBank("GAcTransaction-DR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));

                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (SelectDtData.Rows[i]["amount"].ToString() != "")
                        {
                            Ctemp1 = Ctemp1 + ((SelectDtData.Rows[i]["amount"] == null) ? 0 : Convert.ToDouble(SelectDtData.Rows[i]["amount"].ToString()));
                        }

                    }
                    SelectDtData = BL.SelectCallcashBank("GAcTransaction-CR", AccCode, MdlAuto.StrAccYear, Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy"));

                    //StrSql = "Select sum(amount) from Tbl_GAcTransaction where crentry='" + AccCode + "' and VoucherDate >= '" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "'   and Accyear='" + MdlAuto.StrAccYear + "'";
                    //TheReader = cmd.ExecuteReader();
                    if (SelectDtData.Rows.Count > 0)
                    {
                        if (SelectDtData.Rows[i]["amount"].ToString() != "")
                        {
                            Ctemp2 = Ctemp2 + Convert.ToDouble(SelectDtData.Rows[i]["amount"].ToString());
                        }
                        else
                        {
                            Ctemp2 = Ctemp2 + 0;
                        }
                    }
                    CTotal = Ctemp - Ctemp1 + Ctemp2;
                }
            }
        }

        private void ChkDeletedVoucher_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkDeletedVoucher.Checked == true)
                {
                    ChkCanceledVoucher.Checked = false;
                    ChkEditedVoucher.Checked = false;
                }
                txtOption.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkCanceledVoucher_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkCanceledVoucher.Checked == true)
                {
                    ChkDeletedVoucher.Checked = false;
                    ChkEditedVoucher.Checked = false;
                }
                txtOption.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkEditedVoucher_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkEditedVoucher.Checked == true)
                {
                    ChkDeletedVoucher.Checked = false;
                    ChkCanceledVoucher.Checked = false;
                }
                txtOption.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void RdCleared_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (RdCleared.Checked == true)
                {
                    MdlAuto.StrReportVar = "RptReconClear";
                    MdlAuto.StrTbName = "Tbl_ReconciliationHd";
                    MdlAuto.StrRptName = "Reports\\Recon(Clear).rpt";
                    MdlAuto.StrRptName1 = "Reports\\Recon(Clear).rpt";
                    MdlAuto.StrKeyFld = "AccountCode";
                    MdlAuto.StrKeyFldDescription = "Bank Name";
                    MdlAuto.StrKeyName = "";
                    MdlAuto.StrKeyNameDescription = "";
                    MdlAuto.intKeyType = 0;
                    MdlAuto.StrDateFld = "";
                    MdlAuto.intOptDt = 0;
                    MdlAuto.intOptBas = 0;
                    MdlAuto.intDiffRpt = 0;
                    MdlAuto.strBaseFld = "";
                    MdlAuto.strBaseDescription = "";
                    MdlAuto.strBaseName = "";
                    MdlAuto.strBaseNamedescription = "";
                    MdlAuto.intBaseType = 0;
                    MdlAuto.Strtitle = "Reconciliation Statement (Clear)";
                    MdlAuto.intOptBet = 0;
                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    this.Text = MdlAuto.Strtitle;
                    OptAll.Checked = true;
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

        private void RdNotCleared_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (RdNotCleared.Checked == true)
                {
                    MdlAuto.StrReportVar = "RptReconNotClear";
                    MdlAuto.StrTbName = "ViwQAcReconBal";
                    MdlAuto.StrRptName = "Reports\\Recon(NotClear).rpt";
                    MdlAuto.StrRptName1 = "Reports\\Recon(NotClear).rpt";
                    MdlAuto.StrKeyFld = "BankName";
                    MdlAuto.StrKeyFldDescription = "Bank Name";
                    MdlAuto.StrKeyName = "";
                    MdlAuto.StrKeyNameDescription = "";
                    MdlAuto.intKeyType = 0;
                    MdlAuto.StrDateFld = "";
                    MdlAuto.intOptDt = 0;
                    MdlAuto.intOptBas = 0;
                    MdlAuto.intDiffRpt = 0;
                    MdlAuto.strBaseFld = "";
                    MdlAuto.strBaseDescription = "";
                    MdlAuto.strBaseName = "";
                    MdlAuto.strBaseNamedescription = "";
                    MdlAuto.intBaseType = 0;
                    MdlAuto.Strtitle = "Reconciliation Statement (Not Clear)";
                    MdlAuto.intOptBet = 0;
                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    this.Text = MdlAuto.Strtitle;
                    OptAll.Checked = true;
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

        private void RdInterest_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (RdInterest.Checked == true)
                {
                    MdlAuto.StrReportVar = "BankInsCalc";
                    MdlAuto.StrTbName = "Tbl_InterestCalcHt";
                    MdlAuto.StrRptName = "Reports\\BankInsCalc.rpt";
                    MdlAuto.StrRptName1 = "Reports\\BankInsCalc.rpt";
                    MdlAuto.StrKeyFld = "SINo";
                    MdlAuto.StrKeyFldDescription = "SI No";
                    MdlAuto.StrKeyName = "";
                    MdlAuto.StrKeyNameDescription = "";
                    MdlAuto.intKeyType = 0;
                    MdlAuto.StrDateFld = "SIDt";
                    MdlAuto.intOptDt = 0;
                    MdlAuto.intOptBas = 1;
                    MdlAuto.intDiffRpt = 0;
                    MdlAuto.strBaseFld = "AccNo";
                    MdlAuto.strBaseDescription = "Bank Account No";
                    MdlAuto.strBaseName = "";
                    MdlAuto.strBaseNamedescription = "";
                    MdlAuto.intBaseType = 0;
                    MdlAuto.Strtitle = "Bank Interest Calculation Details";
                    MdlAuto.intOptBet = 0;
                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    this.Text = MdlAuto.Strtitle;
                    OptAll.Checked = true;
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

        private void TxtYear_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.StrReportVar == "OTClaim" || MdlAuto.StrReportVar == "LateCountLOP" || MdlAuto.StrReportVar == "LOPDetails" || MdlAuto.StrReportVar == "OTClaimEmp" || MdlAuto.StrReportVar == "OTPermission")
                {
                    String Month = CmbMonth.Text;
                    switch (Month)
                    {
                        case "Jan":
                            MonthNo = 1;
                            break;
                        case "Feb":
                            MonthNo = 2;
                            break;
                        case "Mar":
                            MonthNo = 3;
                            break;
                        case "Apr":
                            MonthNo = 4;
                            break;
                        case "May":
                            MonthNo = 5;
                            break;
                        case "Jun":
                            MonthNo = 6;
                            break;
                        case "Jul":
                            MonthNo = 7;
                            break;
                        case "Aug":
                            MonthNo = 8;
                            break;
                        case "Sep":
                            MonthNo = 9;
                            break;
                        case "Oct":
                            MonthNo = 10;
                            break;
                        case "Nov":
                            MonthNo = 11;
                            break;
                        case "Dec":
                            MonthNo = 12;
                            break;
                    }
                    String Year = "";
                    if (MonthNo == 1)
                    {
                        MonthNo = 13;
                        Year = (Convert.ToInt16(TxtYear.Text) - 1).ToString();
                    }
                    else
                    {
                        Year = TxtYear.Text;
                    }
                    txtdtfrom.Text = "26/" + (MonthNo - 1) + "/" + Year + "";
                    if (MonthNo == 13)
                    {
                        MonthNo = 1;
                    }
                    txtdtto.Text = "25/" + (MonthNo) + "/" + TxtYear.Text + "";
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