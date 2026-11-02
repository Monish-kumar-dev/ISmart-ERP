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
using System.IO;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmRepNew : Form
    {
        string StrRptDest;
        int strOptBase;
        int MonthNo = 0;

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        SqlConnection con;
        SqlCommand cmd;
        DataRow DRow;
        Double temp, temp1, temp2;
        Double Ctemp, Ctemp1, Ctemp2, CTotal;
        Double Total;
        String AccCode, AccName, AccYr, SchCategory, accmode, OpenAccMode;
        String ReportName = "";
        DataTable DtData = new DataTable();
        DataTable DtData1, DtData2, DtData3, DtData7, DtPOcheck;//, DtData;
        public string strFormula;

        public FrmRepNew()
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
                    if (MdlAuto.StrReportVar == "SCPOAMdRpt")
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
                else if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                {
                    txtOption.Text = FrmView.listvar;
                }
                else if (MdlAuto.StrReportVar == "GateInwardSupplier")
                {
                    txtOption.Text = FrmView.listvar;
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
                    txtdtfrom.Text = "01/04/" + SW.STGenAccYear().ToString().Substring(0, 4);
                    checkBox1.Visible = false;

                    if (MdlAuto.intOptBet == 1)
                    {
                        OptBetweenDates.Visible = true;
                        checkBox1.Visible = false;
                    }
                    if (MdlAuto.intOptBas == 1)
                    {
                        lblBase.Visible = true;
                        txtBased.Visible = true;
                        checkBox1.Visible = false;
                    }
                    else
                    {
                        lblBase.Visible = false;
                        txtBased.Visible = false;
                        checkBox1.Visible = false;
                    }
                    LblAccountYear.Visible = false;
                    CmbAccountYear.Visible = false;
                    if (MdlAuto.StrReportVar == "SubGrn" || MdlAuto.StrReportVar == "SCDC" || MdlAuto.StrReportVar == "FlashReportNew")
                    {
                        LblAccountYear.Visible = true;
                        CmbAccountYear.Visible = true;
                        checkBox1.Visible = false;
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
                    checkBox1.Visible = false;
                }
                if (MdlAuto.StrReportVar == "Inspection")
                {

                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    LblBase2.Text = MdlAuto.strBaseNamedescription;
                    txtOption.Visible = true;
                    txtBased.Visible = true;
                    lblOption.Visible = true;
                    lblBase.Visible = true;
                    TxtBase2.Visible = true;
                    LblBase2.Visible = true;
                    txtdtfrom.Visible = true;
                    txtdtto.Visible = true;
                    LblFrom.Visible = true;
                    LblTo.Visible = true;
                    DTPFrom.Visible = true;
                    DTPTo.Visible = true;
                    LblFrom.Text = "From";
                    LblTo.Text = "To";
                    checkBox1.Visible = false;
                    return;

                }

                if (MdlAuto.StrReportVar == "SCInspection")
                {

                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    LblBase2.Text = MdlAuto.strBaseNamedescription;
                    txtOption.Visible = true;
                    txtBased.Visible = true;
                    lblOption.Visible = true;
                    lblBase.Visible = true;
                    TxtBase2.Visible = true;
                    LblBase2.Visible = true;
                    txtdtfrom.Visible = true;
                    txtdtto.Visible = true;
                    LblFrom.Visible = true;
                    LblTo.Visible = true;
                    DTPFrom.Visible = true;
                    DTPTo.Visible = true;
                    LblFrom.Text = "From";
                    LblTo.Text = "To";
                    checkBox1.Visible = false;
                    return;

                }
                if (MdlAuto.StrReportVar == "FinalInspection")
                {
                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    txtOption.Visible = true;
                    txtBased.Visible = true;
                    lblOption.Visible = true;
                    lblBase.Visible = true;
                    txtdtfrom.Visible = true;
                    txtdtto.Visible = true;
                    LblFrom.Visible = true;
                    LblTo.Visible = true;
                    DTPFrom.Visible = true;
                    DTPTo.Visible = true;
                    LblFrom.Text = "From";
                    LblTo.Text = "To";
                    checkBox1.Visible = false;
                    return;
                }
                if (MdlAuto.StrReportVar == "PredisInspection")
                {
                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    txtOption.Visible = true;
                    txtBased.Visible = true;
                    lblOption.Visible = true;
                    lblBase.Visible = true;
                    txtdtfrom.Visible = true;
                    txtdtto.Visible = true;
                    LblFrom.Visible = true;
                    LblTo.Visible = true;
                    DTPFrom.Visible = true;
                    DTPTo.Visible = true;
                    LblFrom.Text = "From";
                    LblTo.Text = "To";
                    checkBox1.Visible = false;
                    return;
                }
                if (MdlAuto.StrReportVar == "InvoiceRet")
                {
                    CmbAccountYear.Visible = true;
                    LblAccountYear.Visible = true;
                    CmbAccountYear.Visible = true;
                    checkBox1.Visible = false;
                    CmbAccountYear.SelectedIndex = -1;
                }
                if (MdlAuto.StrReportVar == "FlashReportNew")
                {
                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    lblOption.Visible = true;
                    txtOption.Visible = true;
                    txtBased.Visible = false;
                    lblBase.Visible = false;
                    txtdtfrom.Visible = false;
                    txtdtto.Visible = false;
                    LblFrom.Visible = false;
                    LblTo.Visible = false;
                    DTPFrom.Visible = false;
                    DTPTo.Visible = false;
                    checkBox1.Visible = false;
                    //LblFrom.Text = "From";
                    //LblTo.Text = "To";
                    return;
                }
                if (MdlAuto.StrReportVar == "DNote")
                {
                    CmbAccountYear.Visible = true;
                    LblAccountYear.Visible = true;
                    checkBox1.Visible = false;
                    CmbAccountYear.SelectedIndex = -1;
                    if (MdlAuto.CompanyName == "RJ")
                    {
                        CmbAccountYear.Visible = false;
                        LblAccountYear.Visible = false;
                        checkBox1.Visible = false;
                    }
                }
                if (MdlAuto.StrReportVar == "CustomerQuotation")
                {
                    ChkCumulative.Visible = true;
                    ChkCumulative.Text = "Included Techincal Document";
                    checkBox1.Visible = false;

                }
                if (MdlAuto.StrReportVar == "SCPORpt" || MdlAuto.StrReportVar == "SCPOAMdRpt")
                {
                    LblBase2.Text = MdlAuto.strBaseNamedescription;
                    TxtBase2.Visible = true;
                    LblBase2.Visible = true;
                    checkBox1.Visible = false;
                }
                if (MdlAuto.StrReportVar == "JobcardOperation")
                {
                    LblBase2.Text = MdlAuto.strBaseNamedescription;
                    TxtBase2.Visible = true;
                    LblBase2.Visible = true;
                    checkBox1.Visible = false;
                }
                if (MdlAuto.StrReportVar == "BreakDownReport" || MdlAuto.StrReportVar == "BreakDownMaintanceRpt" || MdlAuto.StrReportVar == "MDAREPORT")
                {
                    txtBased.Visible = false;
                    checkBox1.Visible = false;
                }
                if (MdlAuto.StrReportVar == "OTWagesReport")
                {
                    checkBox1.Visible = false;
                    OptBetweenDates.Visible = false;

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
              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void RepCall()        
         {
             try
             {
                 string strFormula = "";

                 groupBox3.Visible = false;

                 #region Ledger Detail

                 if (MdlAuto.StrReportVar == "ItemLedger")
                 {
                     ItemLedger();
                     return;
                 }

                 if (MdlAuto.StrReportVar == "PartLedger")
                 {
                     PartLedger();
                     return;
                 }

                 if (MdlAuto.StrReportVar == "SubConLedger")
                 {

                     SubConLedger();
                     return;
                 }

                 #endregion


                 if (MdlAuto.StrReportVar == "OTWagesReport")
                 {
                     DateTime stdate = Convert.ToDateTime(txtdtfrom.Text);
                     DateTime enddate = Convert.ToDateTime(txtdtto.Text);
                     strFormula = "";

                     strFormula = "{vw_OT_Wages_Report.FromDate} = '" +
                         stdate.ToString("yyyy-MM-dd") + "'";

                     if (txtOption.Text != "")
                     {
                         strFormula = strFormula + " and ({vw_OT_Wages_Report.WorkingLocation} = '" +
    txtOption.Text + "')";
                     }

                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt",
                         Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                     frmrep.Show();
                     return;
                 }

                 int Count1 = SW.ChkRecords(MdlAuto.StrTbName);
                 if (Count1 > 0)
                 {
                     if (OptAll.Checked == true)
                     {

                         if (StrRptDest == "Preview")
                         {
                             if (!string.IsNullOrEmpty(Convert.ToString(MdlAuto.StrRptAccYear)))
                             {
                                 strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrRptAccYear + "} = '") + MdlAuto.StrAccYear + "')";
                             }
                             else
                             {
                                 strFormula = "";
                             }

                             //#region Other Reports

                             //if (MdlAuto.StrReportVar == "Attendance")
                             //{
                             //    if (CmbRptType.Text == "Punch Report")
                             //    {
                             //        MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                             //        MdlAuto.StrTbName = "ViwAttendaceDetRpt";
                             //        MdlAuto.StrKeyFld = "EmployeeCode";
                             //        FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula, "Bt", "", "", 0, "CSV");
                             //        FrmRptView.Show();
                             //    }
                             //    else if (CmbRptType.Text == "Attendance Register")
                             //    {
                             //        MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                             //        MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                             //        MdlAuto.StrKeyFld = "EmployeeCode";
                             //        FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                             //        FrmRptView.Show();
                             //    }
                             //    else if (CmbRptType.Text == "Employee Attendance")
                             //    {
                             //        MdlAuto.StrRptName1 = "AttendanceEmployeeDate.rpt";
                             //        MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                             //        MdlAuto.StrKeyFld = "EmployeeCode";
                             //        FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployeeDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                             //        FrmRptView.Show();

                             //    }
                             //}

                             //#endregion
                             if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                             {

                                 MaintainenceCheckList();
                                 return;
                             }

                             if (!string.IsNullOrEmpty(Convert.ToString(strFormula.Trim())))
                             {
                                 FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, "", "all", "", "", 0, "");
                                 frmrep.Show();
                             }

                             else
                             {
                                 FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                 frmrep.Show();
                             }
                         }
                         else if (StrRptDest == "Print")
                         {
                             if (!string.IsNullOrEmpty(Convert.ToString(MdlAuto.StrRptAccYear)))
                             {
                                 strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrRptAccYear + "} = '") + MdlAuto.StrAccYear + "')";
                             }
                             else
                             {
                                 strFormula = "";
                             }

                             //#region Other Reports

                             //if (MdlAuto.StrReportVar == "Attendance")
                             //{
                             //    if (CmbRptType.Text == "Punch Report")
                             //    {
                             //        MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                             //        MdlAuto.StrTbName = "ViwAttendaceDetRpt";
                             //        MdlAuto.StrKeyFld = "EmployeeCode";
                             //        //strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                             //        FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula, "Bt", "", "", 0, "CSV");
                             //        FrmRptView.Show();
                             //    }
                             //    else if (CmbRptType.Text == "Attendance Register")
                             //    {
                             //        MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                             //        MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                             //        MdlAuto.StrKeyFld = "EmployeeCode";
                             //        // strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                             //        FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                             //        FrmRptView.Show();
                             //    }
                             //    else if (CmbRptType.Text == "Employee Attendance")
                             //    {
                             //        MdlAuto.StrRptName1 = "AttendanceEmployeeDate.rpt";
                             //        MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                             //        MdlAuto.StrKeyFld = "EmployeeCode";
                             //        //strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                             //        FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployeeDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                             //        FrmRptView.Show();

                             //    }
                             //}


                             //#endregion

                             if (!string.IsNullOrEmpty(Convert.ToString(strFormula.Trim())))
                             {
                                 FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, "", "all", "", "", 0, "");
                                 frmrep.Show();
                             }

                             else
                             {
                                 FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                 frmrep.Show();
                             }

                         }

                     }
                     else if (OptParticular.Checked == true)
                     {

                         if (StrRptDest == "Preview")
                         {
                             if (!string.IsNullOrEmpty(Convert.ToString((txtOption.Text.Trim()))))
                             {
                                 if (Convert.ToInt32(MdlAuto.intKeyType) == 0)
                                 {
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";

                                 }
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 1)
                                 {
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = ") + txtOption.Text + ")";
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 2)
                                 {
                                     strFormula = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtOption.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Day) + ",00,00,00)");
                                 }
                             }
                             if (!string.IsNullOrEmpty(Convert.ToString(txtBased.Text.Trim())))
                             {
                                 if (string.IsNullOrEmpty(strFormula.Trim()))
                                 {

                                     if (Convert.ToInt32(MdlAuto.intBaseType) == 0)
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
                                         strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = '") + txtBased.Text + "')";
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


                             #region Other Reports

                             if (MdlAuto.StrReportVar == "Attendance")
                             {
                                 if (CmbRptType.Text == "Punch Report")
                                 {
                                     MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                                     MdlAuto.StrTbName = "ViwAttendaceDetRpt";
                                     MdlAuto.StrKeyFld = "EmployeeCode";
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                     FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                     FrmRptView.Show();
                                 }
                                 else if (CmbRptType.Text == "Attendance Register")
                                 {
                                     MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                                     MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                                     MdlAuto.StrKeyFld = "EmployeeCode";
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                     FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                     FrmRptView.Show();
                                 }
                                 else if (CmbRptType.Text == "Employee Attendance")
                                 {
                                     MdlAuto.StrRptName1 = "AttendanceEmployeeDate.rpt";
                                     MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                                     MdlAuto.StrKeyFld = "EmployeeCode";
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                     FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployeeDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                     FrmRptView.Show();

                                 }
                             }

                             if (MdlAuto.StrReportVar == "DNoteInvoice")
                             {
                                 if (txtBased.Text != "")
                                 {
                                     if (SW.SWGet_Name("Type", "Tbl_DebitNoteHt", "DebitNoteNo", txtBased.Text) == "One to one")
                                     {

                                         FrmRptView frmrep1 = new FrmRptView("Reports//debiltNoteInvoiceonetoone.rpt", strFormula, "", "", "", 0, "");
                                         frmrep1.Show();
                                         return;
                                     }
                                     else
                                     {
                                         FrmRptView frmrep = new FrmRptView("Reports//DebitAnnx.rpt", strFormula, "", "", "", 0, "");
                                         frmrep.Show();
                                         FrmRptView frmrep1 = new FrmRptView("Reports//debiltNoteInvoice.rpt", strFormula, "", "", "", 0, "");
                                         frmrep1.Show();
                                         return;

                                     }
                                 }
                                 else
                                 {
                                     if (SW.SWGet_Name("Type", "Tbl_DebitNoteHt", "DebitNoteNo", txtOption.Text) == "One to one")
                                     {

                                         FrmRptView frmrep1 = new FrmRptView("Reports//debiltNoteInvoiceonetoone.rpt", strFormula, "", "", "", 0, "");
                                         frmrep1.Show();
                                         return;
                                     }
                                     else
                                     {
                                         FrmRptView frmrep = new FrmRptView("Reports//DebitAnnx.rpt", strFormula, "", "", "", 0, "");
                                         frmrep.Show();
                                         FrmRptView frmrep1 = new FrmRptView("Reports//debiltNoteInvoice.rpt", strFormula, "", "", "", 0, "");
                                         frmrep1.Show();
                                         return;

                                     }
                                 }

                             }
                             //outstanding

                             if (MdlAuto.StrReportVar == "OutStandingRemainder")
                             {
                                 strFormula = strFormula + "  and {ReceiptPending.InvoiceDate} <=CDateTime ('" + txtdtfrom.Text + "')";
                                 FrmRptView frmrep3 = new FrmRptView("Reports//OutStandingRemainder.rpt", strFormula, "all", "", "", 0, "");
                                 frmrep3.Show();
                                 return;
                             }

                             //outstanding Ageing

                             if (MdlAuto.StrReportVar == "OutStandingAgeing")
                             {
                                 BL.SelectDebitNote(txtOption.Text, "InsertDueDt", "", "", "", "", txtdtfrom.Text, "");
                                 //strFormula = strFormula + "  and {ReceiptPending.InvoiceDate} <=CDateTime ('" + txtdtfrom.Text + "')";
                                 strFormula = strFormula;
                                 FrmRptView frmrep3 = new FrmRptView("Reports//OutstandingAgeing.rpt", strFormula, "all", "", "", 0, "");
                                 frmrep3.Show();
                                 return;
                             }

                             // Invoice Report

                             if (MdlAuto.StrReportVar == "InvWareHouse")
                             {
                                 FrmRptView frmrep3 = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "TRIPLICATE FOR CENTRAL EXCISE");
                                 frmrep3.Show();
                                 FrmRptView frmrep2 = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "DUPLICATE FOR TRANSPORTER");
                                 frmrep2.Show();
                                 FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "ORIGINAL FOR BUYER");
                                 frmrep1.Show();
                                 FrmRptView frmrep = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "EXTRA COPY");
                                 frmrep.Show();
                                 return;
                             }

                             if (MdlAuto.StrReportVar == "InvoiceRet")
                             {

                                 string Type = SW.SWGet_Name("Type", "Tbl_Invoicehd1", "InvoiceNo", txtBased.Text);
                                 if (Type == "Gensure" || Type == "Kwikonveyors")
                                 {
                                     if (MdlAuto.ini_Report == "1")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceGensure.rpt", strFormula, "all", "", "", 0, "QUADRUPLICATE");
                                         frmrep1.Show();
                                         //FrmRptView frmrep2 = new FrmRptView("Reports//InvoiceGensure.rpt", strFormula, "all", "", "", 0, "TRIPLICATE");
                                         //frmrep2.Show();
                                         //FrmRptView frmrep3 = new FrmRptView("Reports//InvoiceGensure.rpt", strFormula, "all", "", "", 0, "DUPLICATE");
                                         //frmrep3.Show();
                                         //FrmRptView frmrep4 = new FrmRptView("Reports//InvoiceGensure.rpt", strFormula, "all", "", "", 0, "ORIGINAL");
                                         //frmrep4.Show();
                                         return;
                                     }
                                     else
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceGensure.rpt", strFormula, "all", "", "", 0, "");
                                         frmrep1.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     if (MdlAuto.ini_Report == "1")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "QUADRUPLICATE");
                                         frmrep1.Show();
                                         //FrmRptView frmrep2 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "TRIPLICATE");
                                         //frmrep2.Show();
                                         //FrmRptView frmrep3 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "DUPLICATE");
                                         //frmrep3.Show();
                                         //FrmRptView frmrep4 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "ORIGINAL");
                                         //frmrep4.Show();
                                         return;
                                     }
                                     else
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "");
                                         frmrep1.Show();
                                         return;
                                     }
                                 }


                             }


                             if (MdlAuto.StrReportVar == "ExportInvoice")
                             {

                                 string Type = SW.SWGet_Name("InvoiceType", "Tbl_ExportInvHd", "ExportInvoiceNo", txtBased.Text);
                                 // if (Type == "Gensure" || Type == "Kwikonveyors")
                                 {
                                     if (MdlAuto.ini_Report == "1")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//ExportInvoice.rpt", strFormula, "all", "", "", 0, "QUADRUPLICATE");
                                         frmrep1.Show();
                                         FrmRptView frmrep2 = new FrmRptView("Reports//ExportInvoice.rpt", strFormula, "all", "", "", 0, "TRIPLICATE");
                                         frmrep2.Show();
                                         FrmRptView frmrep3 = new FrmRptView("Reports//ExportInvoice.rpt", strFormula, "all", "", "", 0, "DUPLICATE");
                                         frmrep3.Show();
                                         FrmRptView frmrep4 = new FrmRptView("Reports//ExportInvoice.rpt", strFormula, "all", "", "", 0, "ORIGINAL");
                                         frmrep4.Show();
                                         return;
                                     }
                                     else
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//ExportInvoice.rpt", strFormula, "all", "", "", 0, "");
                                         frmrep1.Show();
                                         return;
                                     }
                                 }


                             }


                             if (MdlAuto.StrReportVar == "FinalInspection")
                             {
                                 if (SW.FINALINSPRPT == "1")
                                 {

                                     string Type = SW.SWGet_Name("JobCardNo", "Tbl_FinalInspJob", "InspNo", txtOption.Text);
                                     string CustCode = SW.SWGet_Name("CustCode", "Tbl_JobCard", "JobCardNo", Type.ToString());
                                     if (CustCode == "C004")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//SupplierPDIRCum.rpt", strFormula, "all", "", "", 0, "QUADRUPLICATE");
                                         frmrep1.Show();
                                         return;
                                     }
                                     else if (CustCode == "C011" || CustCode == "C012")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//FinalInsp(Dimensional).rpt", strFormula, "all", "", "", 0, "QUADRUPLICATE");
                                         frmrep1.Show();
                                         return;
                                     }
                                     else if (CustCode == "C018")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//FinalInspIncomingRpt.rpt", strFormula, "all", "", "", 0, "QUADRUPLICATE");
                                         frmrep1.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//FinalInsp.rpt", strFormula, "all", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }
                             }
                             if (MdlAuto.StrReportVar == "PredisInspection")
                             {

                                 String Invoice = txtOption.Text;
                                 string Type = SW.SWGet_Name("ReportName", "Tbl_PredisInspHd", "InvoiceNo", Invoice.ToString());
                                 if (Type != "")
                                 {

                                     FrmRptView frmrep1 = new FrmRptView("Reports//" + Type + "Reports//PredispatchInsp.rpt", strFormula, "", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }


                                 else
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//PredispatchInsp.rpt", strFormula, "all", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }

                                 DataTable DtFill = new DataTable();
                                 DtFill = BL.PredispInspSelect("SelectMgrnInvoice", Invoice, "", "", "", "", "", "");
                                 int row = DtFill.Rows.Count;
                                 if (row > 0)
                                 {
                                     for (int i = 0; i < row; i++)
                                     {

                                         if (Convert.ToString(DtFill.Rows[i]["CertNo1"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString(DtFill.Rows[i]["CertNo1"]));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo2"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo2"])));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo3"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo3"])));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo4"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo4"])));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo5"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo5"])));
                                         }


                                     }
                                 }

                             }


                             if (MdlAuto.StrReportVar == "ExportPackingInvoice")
                             {

                                 string Type = SW.SWGet_Name("InvoiceType", "Tbl_ExportInvHd", "ExportInvoiceNo", txtBased.Text);
                                 // if (Type == "Gensure" || Type == "Kwikonveyors")
                                 {
                                     if (MdlAuto.ini_Report == "1")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//PACKING SLIP.rpt", strFormula, "all", "", "", 0, "QUADRUPLICATE");
                                         frmrep1.Show();
                                         FrmRptView frmrep2 = new FrmRptView("Reports//PACKING SLIP.rpt", strFormula, "all", "", "", 0, "TRIPLICATE");
                                         frmrep2.Show();
                                         FrmRptView frmrep3 = new FrmRptView("Reports//PACKING SLIP.rpt", strFormula, "all", "", "", 0, "DUPLICATE");
                                         frmrep3.Show();
                                         FrmRptView frmrep4 = new FrmRptView("Reports//PACKING SLIP.rpt", strFormula, "all", "", "", 0, "ORIGINAL");
                                         frmrep4.Show();
                                         return;
                                     }
                                     else
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//PACKING SLIP.rpt", strFormula, "all", "", "", 0, "");
                                         frmrep1.Show();
                                         return;
                                     }
                                 }
                             }


                             #endregion

                             if (MdlAuto.StrReportVar == "SubGrn")
                             {
                                 if ((CmbAccountYear.Text == "General") || (CmbAccountYear.Text == "NPD") || (CmbAccountYear.Text == "Discrete"))
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//SubGrn.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//SubGrnShering.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                             }
                             else if (MdlAuto.StrReportVar == "SCDC")
                             {
                                 if (CmbAccountYear.Text == "General" || CmbAccountYear.Text == "SubContractor Item")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//SCDC.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 else if (CmbAccountYear.Text == "Discrete")
                                 {

                                     FrmRptView frmrep = new FrmRptView("Reports//DiscreteDC.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 //else if (CmbAccountYear.Text == "Laser")
                                 //{
                                 //    String Entryno = SW.SWGet_Name("layoutno", "ViwScdclaser", "DesMemoNo", txtBased.Text);
                                 //    String Path = SW.SWGet_Name("DrawingPath", "viwNestingLaser", "EntryNo", Entryno);
                                    
                                 //    FrmRptView frmrep = new FrmRptView("Reports//LaserSCDC.rpt", strFormula, "", "", "", 0, "");
                                 //    frmrep.Show();



                                 //    // PDF Open
                                 //    if (!string.IsNullOrEmpty(Path) && File.Exists(Path))
                                 //    {
                                 //        System.Diagnostics.Process.Start(new ProcessStartInfo
                                 //        {
                                 //            FileName = Path,
                                 //            UseShellExecute = true
                                 //        });
                                 //    }
                                 //    else
                                 //    {
                                 //        MessageBox.Show(
                                 //            "Drawing PDF file not found.\n\n" + Path,
                                 //            "PDF Not Found",
                                 //            MessageBoxButtons.OK,
                                 //            MessageBoxIcon.Warning
                                 //        );
                                 //    }


                                 //    return;



                                 //}
                                 else if (CmbAccountYear.Text == "Laser")
                                 {
                                     String Entryno = SW.SWGet_Name("layoutno", "ViwScdclaser", "DesMemoNo", txtBased.Text);

                                     DataTable selectDtData = new DataTable();

                                     selectDtData = BL.SelectGateInward( Entryno, "SelectScDcLaser","","","","","","", MdlAuto.StrAccYearNew  );

                                      // Show Report
                                     FrmRptView frmrep = new FrmRptView("Reports//LaserSCDC.rpt",strFormula,"","","",0,"" );
                                     frmrep.Show();

                                     // Open all PDF files
                                     if (selectDtData != null &&
                                         selectDtData.Rows.Count > 0 &&
                                         //selectDtData.Columns.Contains("DrawingPath"))
                                          selectDtData.Columns.Contains("NewDrawingPath"))
                                     {
                                         foreach (DataRow row in selectDtData.Rows)
                                         {
                                            //string pdfPath = row["DrawingPath"].ToString();
                                             string pdfPath = row["NewDrawingPath"].ToString();

                                             if (!string.IsNullOrEmpty(pdfPath) &&
                                                 System.IO.File.Exists(pdfPath))
                                             {
                                                 System.Diagnostics.Process.Start(pdfPath);
                                             }
                                         }
                                     }

                                     return;
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//ShearingSCDC.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                             }

                             else if (MdlAuto.StrReportVar == "DNote")
                             {
                                 if (CmbAccountYear.Text == "Against Ref")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debiltNote.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 else if (CmbAccountYear.Text == "New Ref")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debiltNoteNewRef.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 else if (CmbAccountYear.Text == "Supplementary")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debitNoteSuppTCS.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                    
                                 }
                                 if (MdlAuto.CompanyName == "RJ")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debiltNote.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 
                             }
                             else if (MdlAuto.StrReportVar == "CustomerQuotation")
                             {
                                 if (ChkCumulative.Checked == true)
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//CustomerQuotation1.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     FrmRptView frmrep1 = new FrmRptView("Reports//CustomerQuotationTechinical.rpt", strFormula, "", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }
                                 else
                                 {
                                     String Approvepo = SW.SWGet_Name("QuotSepDis", "Tbl_SalesSettingScreen", "QuotSepDis", "Yes");
                                     if (Approvepo == "Yes")
                                     {
                                         if (txtOption.Text != "")
                                         {
                                             String SS = SW.SWGet_Name("DisAmt", "Tbl_QuotationHd", "QuotationNo", txtOption.Text); //Select * from Tbl_QuotationHd where QuotationNo='MB00216/2019-2020'
                                             if (SS == "")
                                             {
                                                 SS = "0.00";
                                             }
                                             if (Convert.ToDouble(SS) > 0)
                                             {
                                                 FrmRptView frmrep = new FrmRptView("Reports//CustomerQuotationwithdiscount.rpt", strFormula, "", "", "", 0, "");
                                                 frmrep.Show();
                                                 return;

                                             }
                                             else
                                             {
                                                 FrmRptView frmrep = new FrmRptView("Reports//CustomerQuotation.rpt", strFormula, "", "", "", 0, "");
                                                 frmrep.Show();
                                                 return;
                                             }
                                         }
                                         else
                                         {
                                             FrmRptView frmrep = new FrmRptView("Reports//CustomerQuotation.rpt", strFormula, "", "", "", 0, "");
                                             frmrep.Show();
                                             return;
                                         }
                                     }
                                     else
                                     {
                                         FrmRptView frmrep = new FrmRptView("Reports//CustomerQuotation.rpt", strFormula, "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                 }


                             }
                             else if (MdlAuto.StrReportVar == "SCPORpt")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     if (strFormula != "")
                                     {
                                         strFormula = strFormula + " and ({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')";
                                     }
                                     else
                                     {
                                         strFormula = "  ({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')";
                                     }
                                     String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                     String PONOApproved = SW.SWGet_Name("Status", "Tbl_SCPOHd", "PONo", TxtBase2.Text);
                                     if (ApprovedPoPrint == "Yes")
                                     {
                                         if (PONOApproved != "Approved")
                                         {
                                             MessageBox.Show("This PoNo has not been Approved");
                                             return;
                                         }
                                     }
                                     String PoNoChk = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHD", "PONO", TxtBase2.Text);
                                     if (TxtBase2.Text == PoNoChk)
                                     {
                                         if (MessageBox.Show("This  PoNo has been Moved to PoAmd Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                         {
                                             FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, "({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')", "", "", "", 0, "");
                                             frmrep.Show();
                                             return;
                                         }
                                     }
                                     else
                                     {
                                         FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, "({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')", "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }


                             }

                             else if (MdlAuto.StrReportVar == "JobcardOperation")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     if (strFormula != "")
                                     {
                                         strFormula = strFormula + " and ({viwjobarddrawing.OpCode}='" + TxtBase2.Text + "')";
                                     }
                                     else
                                     {
                                         strFormula = "  ({viwjobarddrawing.OpCode}='" + TxtBase2.Text + "')";
                                     }


                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;

                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }


                             }
                             else if (MdlAuto.StrReportVar == "SCPOAMdRpt")
                             {
                                 string TermsAMDPONO = SW.SWGet_Name("SubConPoAmdNo", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtBase2.Text);
                                 string TermsPONO = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TermsAMDPONO);
                                 BL.SUPPPOAMENCRYSTALRPT(TermsAMDPONO, TermsPONO, "SubConPoAmd");

                                 String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                 String PONOApproved = SW.SWGet_Name("Status", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtBase2.Text);
                                 if (ApprovedPoPrint == "Yes")
                                 {
                                     if (PONOApproved != "Approved")
                                     {
                                         MessageBox.Show("This PoNo has not been Approved");
                                         return;
                                     }
                                 }

                                 //FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                 //frmrep.Show();
                                 //return;
                                 FrmRptView frmrep = new FrmRptView("Reports//SCPoAmend.rpt", ("({Tbl_SubConPoAmdHD.SubConPoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();
                                 return;
                             }

                             else if (MdlAuto.StrReportVar == "STOutward")
                             {

                                 string processtype = SW.SWGet_Name("ProcessType", "Tbl_STOutwardHd", "OutwardNo", txtBased.Text);

                                 if (processtype == "ST")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//STOutwardTrans.rpt", ("({Tbl_STOutwardHd.OutwardNo} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }

                                 else
                                 {

                                     FrmRptView frmrep = new FrmRptView("Reports//STOutward.rpt", ("({Tbl_STOutwardHd.OutwardNo} = '") + txtBased.Text + "')", "Bt", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                             }



                             else
                             {
                                 FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                 frmrep.Show();

                             }

                         }
                         else if (StrRptDest == "Print")
                         {
                             if (!string.IsNullOrEmpty(Convert.ToString(txtOption.Text.Trim())))
                             {
                                 if (Convert.ToInt32(MdlAuto.intKeyType) == 0)
                                 {
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";

                                 }
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 1)
                                 {
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = ") + txtOption.Text + ")";
                                 }
                                 else if (Convert.ToInt32(MdlAuto.intKeyType) == 2)
                                 {
                                     strFormula = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} =CDateTime(" + Convert.ToString(Convert.ToDateTime(txtOption.Text).Year) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Month) + "," + Convert.ToString(Convert.ToDateTime(txtOption.Text).Day) + ",00,00,00)");
                                 }
                             }
                             if (!string.IsNullOrEmpty(Convert.ToString(txtBased.Text.Trim())))
                             {
                                 if (string.IsNullOrEmpty(strFormula.Trim()))
                                 {

                                     if (Convert.ToInt32(MdlAuto.intBaseType) == 0)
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
                                         strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = '") + txtBased.Text + "')";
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


                             if (MdlAuto.CompanyName == "ANNAI ENTERPRISES" && StrRptDest == "Print" && MdlAuto.StrReportVar == "SCPOAMdRpt")
                             {

                                 String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                 String PONOApproved = SW.SWGet_Name("Status", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtBase2.Text);
                                 if (ApprovedPoPrint == "Yes")
                                 {
                                     if (PONOApproved != "Approved")
                                     {
                                         MessageBox.Show("This PoNo has not been Approved");
                                         return;
                                     }
                                 }
                                 DataSet DS = new DataSet();
                                 DS = BL.Purchasesettingscreenselectdt("SubcontractorpoReport", "");

                                 string TermsAMDPONO = SW.SWGet_Name("SubConPoAmdNo", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtBase2.Text);
                                 string TermsPONO = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TermsAMDPONO);
                                 BL.SUPPPOAMENCRYSTALRPT(TermsAMDPONO, TermsPONO, "SubConPoAmdNew");

                                 FrmRptView frmrep = new FrmRptView("Reports//SCPoAmend.rpt", ("({Tbl_SubConPoAmdHD.SubConPoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                 frmrep.Show();


                             }
                             if (MdlAuto.StrReportVar == "DNoteInvoice")
                             {

                                 FrmRptView frmrep = new FrmRptView("Reports//DebitAnnx.rpt", strFormula, "", "", "", 0, "");
                                 frmrep.Show();


                                 FrmRptView frmrep1 = new FrmRptView("Reports//debiltNoteInvoice.rpt", strFormula, "", "", "", 0, "");
                                 frmrep1.Show();
                                 return;

                             }
                             #region Other Reports


                             if (MdlAuto.StrReportVar == "InvWareHouse")
                             {
                                 FrmRptView frmrep3 = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "TRIPLICATE FOR CENTRAL EXCISE");
                                 frmrep3.Show();
                                 FrmRptView frmrep2 = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "DUPLICATE FOR TRANSPORTER");
                                 frmrep2.Show();
                                 FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "ORIGINAL FOR BUYER");
                                 frmrep1.Show();
                                 FrmRptView frmrep = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "EXTRA COPY");
                                 frmrep.Show();
                             }

                             if (MdlAuto.StrReportVar == "InvoiceRet")
                             {
                                 string Type = SW.SWGet_Name("Type", "Tbl_Invoicehd1", "InvoiceNo", txtBased.Text);
                                 if (Type == "Gensure" || Type == "Kwikonveyors")
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceGensure.rpt", strFormula, "all", "", "", 0, "STORES");
                                     frmrep1.Show();
                                     return;
                                 }
                                 else
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceNew.rpt", strFormula, "all", "", "", 0, "STORES");
                                     frmrep1.Show();
                                     return;
                                 }
                             }


                             if (MdlAuto.StrReportVar == "Attendance")
                             {
                                 if (CmbRptType.Text == "Punch Report")
                                 {
                                     MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                                     MdlAuto.StrTbName = "ViwAttendaceDetRpt";
                                     MdlAuto.StrKeyFld = "EmployeeCode";
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                     FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                     FrmRptView.Show();
                                 }
                                 else if (CmbRptType.Text == "Attendance Register")
                                 {
                                     MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                                     MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                                     MdlAuto.StrKeyFld = "EmployeeCode";
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                     FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                     FrmRptView.Show();
                                 }
                                 else if (CmbRptType.Text == "Employee Attendance")
                                 {
                                     MdlAuto.StrRptName1 = "AttendanceEmployeeDate.rpt";
                                     MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                                     MdlAuto.StrKeyFld = "EmployeeCode";
                                     strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                     FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployeeDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                     FrmRptView.Show();

                                 }
                             }






                             #endregion
                             if (MdlAuto.StrReportVar == "SubGrn")
                             {


                                 if (CmbAccountYear.Text == "General")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//SubGrn.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//SubGrnShering.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }

                             }
                             else if (MdlAuto.StrReportVar == "SCDC")
                             {
                                 if (CmbAccountYear.Text == "General" || CmbAccountYear.Text == "SubContractor Item")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//SCDC.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 else if (CmbAccountYear.Text == "Discrete")
                                 {

                                     FrmRptView frmrep = new FrmRptView("Reports//DiscreteDC.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 else if (CmbAccountYear.Text == "Laser")
                                 {

                                     FrmRptView frmrep = new FrmRptView("Reports//LaserSCDC.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//ShearingSCDC.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                             }



                             if (MdlAuto.StrReportVar == "DNote")
                             {

                                 if (CmbAccountYear.Text == "Against Ref")
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//debiltNote.rpt", strFormula, "", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }
                                 else if (CmbAccountYear.Text == "New Ref")
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//debiltNoteNewRef.rpt", strFormula, "", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }
                                 else if (CmbAccountYear.Text == "Supplementary")
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//debitNoteSuppTCS.rpt", strFormula, "", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }
                                 if (MdlAuto.CompanyName == "RJ")
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//debiltNote.rpt", strFormula, "", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }

                             }




                             if (MdlAuto.StrReportVar == "PredisInspection")
                             {
                                 String Invoice = txtOption.Text;
                                 string Type = SW.SWGet_Name("ReportName", "Tbl_PredisInspHd", "InvoiceNo", Invoice.ToString());
                                 if (Type != "")
                                 {


                                     //FrmRptView frmrep1 = new FrmRptView("Reports//Type.rpt", strFormula, "", "", "", 0, "");
                                     FrmRptView frmrep1 = new FrmRptView("Reports//" + Type + "Reports//PredispatchInsp.rpt", strFormula, "", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }


                                 else
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//PredispatchInsp.rpt", strFormula, "", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }
                                 DataTable DtFill = new DataTable();
                                 DtFill = BL.PredispInspSelect("SelectMgrnInvoice", Invoice, "", "", "", "", "", "");
                                 int row = DtFill.Rows.Count;
                                 if (row > 0)
                                 {
                                     for (int i = 0; i < row; i++)
                                     {

                                         if (Convert.ToString(DtFill.Rows[i]["CertNo1"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString(DtFill.Rows[i]["CertNo1"]));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo2"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo2"])));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo3"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo3"])));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo4"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo4"])));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo5"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo5"])));
                                         }


                                     }
                                 }


                             }
                             if (MdlAuto.StrReportVar == "SCPORpt")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     if (strFormula != "")
                                     {
                                         strFormula = strFormula + " and ({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')";
                                     }
                                     else
                                     {
                                         strFormula = "  ({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')";
                                     }
                                     String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                     String PONOApproved = SW.SWGet_Name("Status", "Tbl_SCPOHd", "PONo", TxtBase2.Text);
                                     if (ApprovedPoPrint == "Yes")
                                     {
                                         if (PONOApproved != "Approved")
                                         {
                                             MessageBox.Show("This PoNo has not been Approved");
                                             return;
                                         }
                                     }
                                     String PoNoChk = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHD", "PONO", TxtBase2.Text);
                                     if (TxtBase2.Text == PoNoChk)
                                     {
                                         if (MessageBox.Show("This is PoNo has been Moved to PoAmd Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                         {
                                             FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                             frmrep.Show();
                                             return;
                                         }
                                     }
                                     else
                                     {
                                         FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                             }

                             if (MdlAuto.StrReportVar == "JobcardOperation")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     if (strFormula != "")
                                     {
                                         strFormula = strFormula + " and ({viwjobarddrawing.OpCode}='" + TxtBase2.Text + "')";
                                     }
                                     else
                                     {
                                         strFormula = "  ({viwjobarddrawing.OpCode}='" + TxtBase2.Text + "')";
                                     }

                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }

                                 if (MdlAuto.StrReportVar == "SCPOAMdRpt")
                                 {
                                     string TermsAMDPONO = SW.SWGet_Name("SubConPoAmdNo", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtBase2.Text);
                                     string TermsPONO = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TermsAMDPONO);
                                     BL.SUPPPOAMENCRYSTALRPT(TermsAMDPONO, TermsPONO, "SubConPoAmd");
                                     String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                     String PONOApproved = SW.SWGet_Name("Status", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtBase2.Text);
                                     if (ApprovedPoPrint == "Yes")
                                     {
                                         if (PONOApproved != "Approved")
                                         {
                                             MessageBox.Show("This PoNo has not been Approved");
                                             return;
                                         }
                                     }
                                     //FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     //frmrep.Show();
                                     //return;
                                     FrmRptView frmrep = new FrmRptView("Reports//SCPoAmend.rpt", ("({Tbl_SubConPoAmdHD.SubConPoAmdNo} = '") + TxtBase2.Text + "')", "Bt", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }

                                 //outstanding Ageing

                                 if (MdlAuto.StrReportVar == "OutStandingAgeing")
                                 {
                                     BL.SelectDebitNote(txtOption.Text, "InsertDueDt", "", "", "", "", txtdtfrom.Text, "");
                                     strFormula = strFormula + "  and {ReceiptPending.InvoiceDate} <=CDateTime ('" + txtdtfrom.Text + "')";
                                     FrmRptView frmrep = new FrmRptView("Reports//OutstandingAgeing.rpt", strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                 }
                             }
                         }
                     }
                     else if (OptBetweenDates.Checked == true)
                     {
                         DateTime stdate = Convert.ToDateTime(txtdtfrom.Text);
                         DateTime enddate = Convert.ToDateTime(txtdtto.Text);

                         strFormula = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");

                         if (StrRptDest == "Preview")
                         {
                             if (!string.IsNullOrEmpty(Convert.ToString(txtOption.Text.Trim())))
                             {
                                 if (Convert.ToInt32(MdlAuto.intKeyType) == 0)
                                 {
                                     strFormula = strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} = '" + txtOption.Text + "')";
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
                                     strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = '") + txtBased.Text + "')";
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



                             #region Other Reprots

                             if (MdlAuto.StrReportVar == "Attendance")
                             {
                                 if (CmbRptType.Text == "Punch Report")
                                 {
                                     if (txtOption.Text != "")
                                     {
                                         MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                                         MdlAuto.StrTbName = "ViwAttendaceDetRpt";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }
                                     else if (txtOption.Text == "")
                                     {
                                         MdlAuto.StrTbName = "ViwAttendaceDetRpt";
                                         string strFormula1 = "";
                                         int Count2 = SW.ChkRecords(MdlAuto.StrTbName);
                                         if (Count2 > 0)
                                         {
                                             MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                                             MdlAuto.StrTbName = "Tbl_TempEmpAttendanceDet";
                                             MdlAuto.StrKeyFld = "EmployeeCode";
                                             strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                                             FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                                             FrmRptView.Show();
                                         }
                                         else
                                         {
                                             MessageBox.Show("No records found", CompanyName);
                                         }

                                     }
                                 }
                                 if (CmbRptType.Text == "Attendance Register")
                                 {
                                     if (txtOption.Text != "")
                                     {
                                         MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                                         MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }
                                     else
                                     {
                                         string strFormula1 = "";
                                         MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                                         MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }
                                 }
                                 if (CmbRptType.Text == "Employee Attendance")
                                 {
                                     if (txtOption.Text != "")
                                     {
                                         string strFormula1 = "";
                                         MdlAuto.StrRptName1 = "AttendanceEmployeeDate.rpt";
                                         MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                                         strFormula = ((strFormula1 + "and  ({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";

                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployeeDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }
                                     else
                                     {
                                         string strFormula1 = "";
                                         MdlAuto.StrRptName1 = "AttendanceEmployee.rpt";
                                         MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployee.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }
                                 }
                             }


                             #endregion

                             if (MdlAuto.StrReportVar == "SubGrn")
                             {
                                 if (CmbAccountYear.Text != "")
                                 {

                                     if (CmbAccountYear.Text == "General")
                                     {
                                         MdlAuto.StrRptName1 = "Reports//SubGrn.rpt";
                                         MdlAuto.StrTbName = "Tbl_SCGrnHd";
                                         string StrKeyFld1 = "SCGrnType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmrep = new FrmRptView("Reports//SubGrn.rpt", strFormula2, "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                     else
                                     {
                                         MdlAuto.StrRptName1 = "Reports//SubGrnShering.rpt";
                                         MdlAuto.StrTbName = "Tbl_SCGrnHd";
                                         string StrKeyFld1 = "SCGrnType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula2, "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     MessageBox.Show("Please select the Report Type", SW.strCompanyName);
                                     return;
                                 }
                             }
                             else if (MdlAuto.StrReportVar == "DNoteInvoice")
                             {

                                 FrmRptView frmrep = new FrmRptView("Reports//DebitAnnx.rpt", strFormula, "", "", "", 0, "");
                                 frmrep.Show();
                                 FrmRptView frmrep1 = new FrmRptView("Reports//debiltNoteInvoice.rpt", strFormula, "", "", "", 0, "");
                                 frmrep1.Show();
                                 return;

                             }
                             else if (MdlAuto.StrReportVar == "SCDC")
                             {
                                 if (CmbAccountYear.Text != "")
                                 {

                                     if (CmbAccountYear.Text == "General" || CmbAccountYear.Text == "SubContractor Item")
                                     {
                                         MdlAuto.StrRptName1 = "Reports//SCDC.rpt";
                                         MdlAuto.StrTbName = "Tbl_ScDcHd";
                                         string StrKeyFld1 = "DCType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmrep = new FrmRptView("Reports//SCDC.rpt", strFormula2, "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                     else if (CmbAccountYear.Text == "Discrete")
                                     {
                                         MdlAuto.StrRptName1 = "Reports//DiscreteDC.rpt";
                                         MdlAuto.StrTbName = "Tbl_ScDcHd";
                                         string StrKeyFld1 = "DCType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmre = new FrmRptView("Reports//DiscreteDC.rpt", strFormula2, "", "", "", 0, "");
                                         frmre.Show();
                                         return;
                                     }
                                     else if (CmbAccountYear.Text == "Laser")
                                     {
                                         MdlAuto.StrRptName1 = "Reports//LaserSCDC.rpt";
                                         MdlAuto.StrTbName = "Tbl_ScDcHd";
                                         string StrKeyFld1 = "DCType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmre = new FrmRptView("Reports//LaserSCDC.rpt", strFormula2, "", "", "", 0, "");
                                         frmre.Show();
                                         return;
                                     }

                                     else
                                     {
                                         MdlAuto.StrRptName1 = "Reports//ShearingSCDC.rpt";
                                         MdlAuto.StrTbName = "Tbl_ScDcHd";
                                         string StrKeyFld1 = "DCType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula2, "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     MessageBox.Show("Please select the Report Type", SW.strCompanyName);
                                     return;
                                 }
                             }
                             if (MdlAuto.StrReportVar == "FinalInspection")
                             {
                                 if (SW.FINALINSPRPT == "1")
                                 {
                                     string Type = SW.SWGet_Name("JobCardNo", "Tbl_FinalInspJob", "InspNo", txtOption.Text);
                                     string CustCode = SW.SWGet_Name("CustCode", "Tbl_JobCard", "JobCardNo", Type.ToString());
                                     if (CustCode == "C004")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//SupplierPDIRCum.rpt", strFormula, "all", "", "", 0, "QUADRUPLICATE");
                                         frmrep1.Show();
                                         return;
                                     }
                                     else if (CustCode == "C011" || CustCode == "C012")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//FinalInsp(Dimensional).rpt", strFormula, "all", "", "", 0, "QUADRUPLICATE");
                                         frmrep1.Show();
                                         return;
                                     }
                                     else if (CustCode == "C018")
                                     {
                                         FrmRptView frmrep1 = new FrmRptView("Reports//FinalInspIncomingRpt.rpt", strFormula, "all", "", "", 0, "QUADRUPLICATE");
                                         frmrep1.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//FinalInsp.rpt", strFormula, "all", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }
                             }

                             if (MdlAuto.StrReportVar == "PredisInspection")
                             {
                                 String Invoice = txtOption.Text;
                                 string Type = SW.SWGet_Name("ReportName", "Tbl_PredisInspHd", "InvoiceNo", Invoice.ToString());

                                 if (Type != "")
                                 {


                                     //FrmRptView frmrep1 = new FrmRptView("Reports//Type.rpt", strFormula, "", "", "", 0, "");
                                     FrmRptView frmrep1 = new FrmRptView("Reports//" + Type + "Reports//PredispatchInsp.rpt", strFormula, "", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }


                                 else
                                 {
                                     FrmRptView frmrep1 = new FrmRptView("Reports//PredispatchInsp.rpt", strFormula, "", "", "", 0, "");
                                     frmrep1.Show();
                                     return;
                                 }
                                 DataTable DtFill = new DataTable();
                                 DtFill = BL.PredispInspSelect("SelectMgrnInvoice", Invoice, "", "", "", "", "", "");
                                 int row = DtFill.Rows.Count;
                                 if (row > 0)
                                 {
                                     for (int i = 0; i < row; i++)
                                     {

                                         if (Convert.ToString(DtFill.Rows[i]["CertNo1"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString(DtFill.Rows[i]["CertNo1"]));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo2"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo2"])));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo3"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo3"])));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo4"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo4"])));
                                         }
                                         if (Convert.ToString(DtFill.Rows[i]["CertNo5"]) != "")
                                         {
                                             System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo5"])));
                                         }


                                     }
                                 }


                             }

                             else if (MdlAuto.StrReportVar == "DNote")
                             {
                                 if (CmbAccountYear.Text == "Against Ref")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debiltNote.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                     frmrep.Show();
                                 }
                                 else if (CmbAccountYear.Text == "New Ref")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debiltNoteNewRef.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                     frmrep.Show();
                                 }
                                 else if (CmbAccountYear.Text == "Supplementary")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debitNoteSuppTCS.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                     frmrep.Show();
                                 }
                                 if (MdlAuto.CompanyName == "RJ")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debiltNote.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                     frmrep.Show();
                                 }
                             }

                             else if (MdlAuto.StrReportVar == "SCPORpt")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     //if (TxtBase2.Text != "")
                                     //{
                                     //    if (strFormula != "")
                                     //    {
                                     //        strFormula = strFormula + " and ({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')";
                                     //    }
                                     //    else
                                     //    {
                                     //        strFormula = "  ({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')";
                                     //    }
                                     //}
                                     String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                     String PONOApproved = SW.SWGet_Name("Status", "Tbl_SCPOHd", "PONo", TxtBase2.Text);
                                     if (ApprovedPoPrint == "Yes")
                                     {
                                         if (PONOApproved != "Approved")
                                         {
                                             MessageBox.Show("This PoNo has not been Approved");
                                             return;
                                         }
                                     }
                                     String PoNoChk = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHD", "PONO", TxtBase2.Text);
                                     if (txtBased.Text == PoNoChk)
                                     {
                                         if (MessageBox.Show("This PoNo has been Moved to PoAmd Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                         {
                                             FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, "({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')", "", "", "", 0, "");
                                             frmrep.Show();
                                             return;
                                         }
                                     }
                                     else
                                     {
                                         FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, "({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')", "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                             }

                             else if (MdlAuto.StrReportVar == "JobcardOperation")
                             {
                                 if (TxtBase2.Text != "")
                                 {
                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, "({viwjobarddrawing.OpCode}='" + TxtBase2.Text + "')", "", "", "", 0, "");
                                     frmrep.Show();
                                     return;

                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                             }
                             else if (MdlAuto.StrReportVar == "SCPOAMdRpt")
                             {
                                 string TermsAMDPONO = SW.SWGet_Name("SubConPoAmdNo", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtBase2.Text);
                                 string TermsPONO = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TermsAMDPONO);
                                 BL.SUPPPOAMENCRYSTALRPT(TermsAMDPONO, TermsPONO, "SubConPoAmd");
                                 String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                 String PONOApproved = SW.SWGet_Name("Status", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtBase2.Text);
                                 if (ApprovedPoPrint == "Yes")
                                 {
                                     if (PONOApproved != "Approved")
                                     {
                                         MessageBox.Show("This PoNo has not been Approved");
                                         return;
                                     }
                                 }
                                 //FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 //frmrep.Show();
                                 FrmRptView frmrep = new FrmRptView("Reports//SCPoAmend.rpt", ("({Tbl_SubConPoAmdHD.SubConPoAmdNo} = '") + TxtBase2.Text + "')", "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmrep.Show();
                             }
                             else
                             {

                                 FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmrep.Show();
                             }

                         }
                         else if (StrRptDest == "Print")
                         {
                             if (!string.IsNullOrEmpty(Convert.ToString(txtOption.Text.Trim())))
                             {
                                 if (Convert.ToInt32(MdlAuto.intKeyType) == 0)
                                 {
                                     strFormula = strFormula + " and ({" + MdlAuto.StrTbName + "." + MdlAuto.StrKeyFld + "} = '" + txtOption.Text + "')";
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
                                     strFormula = ((strFormula + " and ({" + MdlAuto.StrTbName + ".") + MdlAuto.strBaseFld + "} = '") + txtBased.Text + "')";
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


                             #region Other Reports

                             if (MdlAuto.StrReportVar == "InvWareHouse")
                             {
                                 FrmRptView frmrep3 = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "TRIPLICATE FOR CENTRAL EXCISE");
                                 frmrep3.Show();
                                 FrmRptView frmrep2 = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "DUPLICATE FOR TRANSPORTER");
                                 frmrep2.Show();
                                 FrmRptView frmrep1 = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "ORIGINAL FOR BUYER");
                                 frmrep1.Show();
                                 FrmRptView frmrep = new FrmRptView("Reports//InvoiceWh.rpt", strFormula, "all", "", "", 0, "EXTRA COPY");
                                 frmrep.Show();

                             }
                             else if (MdlAuto.StrReportVar == "Attendance")
                             {
                                 if (CmbRptType.Text == "Punch Report")
                                 {
                                     if (txtOption.Text != "")
                                     {
                                         MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                                         MdlAuto.StrTbName = "ViwAttendaceDetRpt";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }
                                     else
                                     {
                                         string strFormula1 = "";
                                         MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                                         MdlAuto.StrTbName = "ViwAttendaceDetRpt";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }
                                 }
                                 if (CmbRptType.Text == "Attendance Register")
                                 {
                                     if (txtOption.Text != "")
                                     {
                                         MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                                         MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }
                                     else
                                     {
                                         string strFormula1 = "";
                                         MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                                         MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }
                                 }
                                 if (CmbRptType.Text == "Employee Attendance")
                                 {
                                     if (txtOption.Text != "")
                                     {
                                         string strFormula1 = "";
                                         MdlAuto.StrRptName1 = "AttendanceEmployeeDate.rpt";
                                         MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                                         strFormula = ((strFormula1 + "and  ({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                         //strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployeeDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }
                                     else
                                     {
                                         string strFormula1 = "";
                                         MdlAuto.StrRptName1 = "AttendanceEmployee.rpt";
                                         MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                                         MdlAuto.StrKeyFld = "EmployeeCode";
                                         strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                                         FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployee.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                                         FrmRptView.Show();
                                     }

                                 }
                             }

                             #endregion

                             if (MdlAuto.StrReportVar == "SubGrn")
                             {
                                 if (CmbAccountYear.Text != "")
                                 {

                                     if (CmbAccountYear.Text == "General")
                                     {
                                         MdlAuto.StrRptName1 = "Reports//SubGrn.rpt";
                                         MdlAuto.StrTbName = "Tbl_SCGrnHd";
                                         string StrKeyFld1 = "SCGrnType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmrep = new FrmRptView("Reports//SubGrn.rpt", strFormula2, "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                     else
                                     {
                                         MdlAuto.StrRptName1 = "Reports//SubGrnShering.rpt";
                                         MdlAuto.StrTbName = "Tbl_SCGrnHd";
                                         string StrKeyFld1 = "SCGrnType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula2, "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     MessageBox.Show("Please select the Report Type", SW.strCompanyName);
                                     return;
                                 }
                             }
                             else if (MdlAuto.StrReportVar == "DNoteInvoice")
                             {

                                 FrmRptView frmrep = new FrmRptView("Reports//DebitAnnx.rpt", strFormula, "", "", "", 0, "");
                                 frmrep.Show();
                                 FrmRptView frmrep1 = new FrmRptView("Reports//debiltNoteInvoice.rpt", strFormula, "", "", "", 0, "");
                                 frmrep1.Show();
                                 return;

                             }

                             if (MdlAuto.StrReportVar == "DNote")
                             {

                                 if (CmbAccountYear.Text == "Against Ref")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debiltNote.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                     frmrep.Show();
                                 }
                                 else if (CmbAccountYear.Text == "New Ref")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debiltNoteNewRef.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                     frmrep.Show();
                                 }
                                 else if (CmbAccountYear.Text == "Supplementary")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debitNoteSuppTCS.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                     frmrep.Show();
                                 }
                                 if (MdlAuto.CompanyName == "RJ")
                                 {
                                     FrmRptView frmrep = new FrmRptView("Reports//debiltNote.rpt", strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                     frmrep.Show();
                                 }
                             }





                             else if (MdlAuto.StrReportVar == "SCDC")
                             {
                                 if (CmbAccountYear.Text != "")
                                 {

                                     if (CmbAccountYear.Text == "General" || CmbAccountYear.Text == "SubContractor Item")
                                     {
                                         MdlAuto.StrRptName1 = "Reports//SCDC.rpt";
                                         MdlAuto.StrTbName = "Tbl_ScDcHd";
                                         string StrKeyFld1 = "DCType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmrep = new FrmRptView("Reports//SCDC.rpt", strFormula2, "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                     else if (CmbAccountYear.Text == "Discrete")
                                     {
                                         MdlAuto.StrRptName1 = "Reports//DiscreteDC.rpt";
                                         MdlAuto.StrTbName = "Tbl_ScDcHd";
                                         string StrKeyFld1 = "DCType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmre = new FrmRptView("Reports//DiscreteDC.rpt", strFormula2, "", "", "", 0, "");
                                         frmre.Show();
                                         return;
                                     }
                                     else
                                     {
                                         MdlAuto.StrRptName1 = "Reports//SCDC.rpt";
                                         MdlAuto.StrTbName = "Tbl_ScDcHd";
                                         string StrKeyFld1 = "DCType";
                                         string strFormula1, strFormula2 = "";
                                         strFormula1 = (("({" + MdlAuto.StrTbName + ".") + StrKeyFld1 + "} = '") + CmbAccountYear.Text + "')";
                                         strFormula2 = strFormula + "and" + strFormula1;
                                         FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula2, "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     MessageBox.Show("Please select the Report Type", SW.strCompanyName);
                                     return;
                                 }
                             }

                             if (MdlAuto.StrReportVar == "SCPORpt")
                             {

                                 if (TxtBase2.Text != "")
                                 {
                                     //if (TxtBase2.Text != "")
                                     //{
                                     //    if (strFormula != "")
                                     //    {
                                     //        strFormula = strFormula + " and ({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')";
                                     //    }
                                     //    else
                                     //    {
                                     //        strFormula = "  ({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')";
                                     //    }
                                     //}
                                     String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                     String PONOApproved = SW.SWGet_Name("Status", "Tbl_SCPOHd", "PONo", TxtBase2.Text);
                                     if (ApprovedPoPrint == "Yes")
                                     {
                                         if (PONOApproved != "Approved")
                                         {
                                             MessageBox.Show("This PoNo has not been Approved");
                                             return;
                                         }
                                     }
                                     String PoNoChk = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHD", "PONO", TxtBase2.Text);
                                     if (txtBased.Text == PoNoChk)
                                     {
                                         if (MessageBox.Show("This PoNo has been Moved to PoAmd Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                         {
                                             FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, "({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')", "", "", "", 0, "");
                                             frmrep.Show();
                                             return;
                                         }
                                     }
                                     else
                                     {
                                         FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, "({Tbl_SCPOHd.PONO}='" + TxtBase2.Text + "')", "", "", "", 0, "");
                                         frmrep.Show();
                                         return;
                                     }
                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                             }
                             if (MdlAuto.StrReportVar == "JobcardOperation")
                             {

                                 if (TxtBase2.Text != "")
                                 {

                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, "({viwjobarddrawing.OpCode}='" + TxtBase2.Text + "')", "", "", "", 0, "");
                                     frmrep.Show();
                                     return;

                                 }
                                 else
                                 {
                                     FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName1, strFormula, "", "", "", 0, "");
                                     frmrep.Show();
                                     return;
                                 }
                             }
                             else if (MdlAuto.StrReportVar == "SCPOAMdRpt")
                             {
                                 string TermsAMDPONO = SW.SWGet_Name("SubConPoAmdNo", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtBase2.Text);
                                 string TermsPONO = SW.SWGet_Name("PONO", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TermsAMDPONO);
                                 BL.SUPPPOAMENCRYSTALRPT(TermsAMDPONO, TermsPONO, "SubConPoAmd");
                                 String ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                                 String PONOApproved = SW.SWGet_Name("Status", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", TxtBase2.Text);
                                 if (ApprovedPoPrint == "Yes")
                                 {
                                     if (PONOApproved != "Approved")
                                     {
                                         MessageBox.Show("This PoNo has not been Approved");
                                         return;
                                     }
                                 }
                                 //FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 //frmrep.Show();
                                 FrmRptView frmrep = new FrmRptView("Reports//SCPoAmend.rpt", ("({Tbl_SubConPoAmdHD.SubConPoAmdNo} = '") + TxtBase2.Text + "')", "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmrep.Show();
                             }

                             else
                             {

                                 FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                                 frmrep.Show();
                             }

                         }

                     }
                     //}
                     else
                     {
                         MessageBox.Show("No records found", CompanyName);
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
        protected bool ValidateThis()
        {
            bool _ChkFlag = false;
            if (OptAll.Checked == true)
            {
                _ChkFlag = true;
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
                if (MdlAuto.StrReportVar == "WeeklySplit")
                {

                    StrSql = "SELECT DISTINCT O.EmployeeCode, E.EmployeeName FROM OTCalculationHD O LEFT JOIN Tbl_EmployeeMaster E ON O.EmployeeCode = E.EmployeeCode";

                    SW.SWComSearch(StrSql, "", "O.EmployeeCode", "E.EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    return;
                }

                #region Between Date Callsearch

                if (OptBetweenDates.Checked == true)
                {
                    if (MdlAuto.StrReportVar == "ServicePORpt")
                    {
                      
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ServicePOHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.ServicePoNo ='" + txtBased.Text + "' and a.ServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ServicePOHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.ServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "SELECT distinct ServicePoNo,ServicePoDate,PartyCode,PartyName FROM Tbl_ServicePOHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and a.LocationCode ='" + txtOption.Text + "' and a.ServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "SELECT distinct ServicePoNo,ServicePoDate,PartyCode,PartyName FROM Tbl_ServicePOHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and a.ServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ServicePoNo", "ServicePoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "SupCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }



                    if (MdlAuto.StrReportVar == "ServiceAmdqty")
                    {

                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ServicePOAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AmendServicePoNo ='" + txtBased.Text + "' and a.AmendServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ServicePOAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AmendServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {

                                StrSql = "SELECT distinct a.AmendServicePoNo,a.AmendServicePoDate FROM Tbl_ServicePOAmdHd a, Tbl_ServicePOAmdDt b where a.AmendServicePoNo=b.AmendServicePoNo and a.LocationCode ='" + txtOption.Text + "' and a.AmendServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                               // SW.SWComSearch(StrSql, "", "a.AmendServicePoNo", "a.AmendServicePoDate", this, "where", "AmendmentServicePoNo", "AmendmentServicePoDate", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               // StrSql = "SELECT distinct ServicePoNo,ServicePoDate,PartyCode,PartyName FROM Tbl_ServicePOHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and a.LocationCode ='" + txtOption.Text + "' and a.ServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }

                            else
                            {
                                StrSql = "SELECT distinct a.AmendServicePoNo,a.AmendServicePoDate FROM Tbl_ServicePOAmdHd a, Tbl_ServicePOAmdDt b where a.AmendServicePoNo=b.AmendServicePoNo and a.AmendServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "AmendServicePoNo", "AmendServicePoDate", this, "where", "Service PO Amendment ", "Service PO Amendment Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }



                    if (MdlAuto.StrReportVar == "ServicePOAmdRpt")
                    {

                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_servicepoamdhd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AmendServicePoNo ='" + txtBased.Text + "' and a.AmendServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_servicepoamdhd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AmendServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "SELECT distinct AmendServicePoNo,AmendServicePoDate,PartyCode,PartyName FROM Tbl_servicepoamdhd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and a.LocationCode ='" + txtOption.Text + "' and a.AmendServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "SELECT distinct AmendServicePoNo,AmendServicePoDate,PartyCode,PartyName FROM Tbl_servicepoamdhd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and a.AmendServicePoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "AmendServicePoNo", "AmendServicePoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "SupCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }

                    if (MdlAuto.StrReportVar == "CustomerQuotation")
                    {
                        StrSql = "Select a.QuotationNo,a.QuotationDate,a.EnquiryNo,a.CustomerCode,b.CustomerName from Tbl_QuotationHd a, Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode  and a.QuotationDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "a.QuotationNo", "a.QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "a.EnquiryNo", "Enquiry No", "a.CustomerCode", "Customer Code", "b.CustomerName", "Customer Name", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "JobCardDetails")
                    {
                        StrSql = "SELECT distinct a.JobCardNo,a.JobCardDate,a.JobOrderNo,a.ItemCode,b.ItemName,a.ProductType FROM Tbl_JobCard a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  a.JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.JobOrderNo", "Production Schedule No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "a.ProductType", "Type", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "ToolBOM")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct  a.Location,b.LocationName from T001_ToolBomHD a,Tbl_Location b where A.Location=b.LocationCode and a.InternalItemCode ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct  a.Location,b.LocationName from T001_ToolBomHD a,Tbl_Location b where A.Location=b.LocationCode";
                            }
                            SW.SWComSearch(StrSql, "", "a.Location", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct InternalWoNo,InternalWoDate from T001_ToolBomHD where  Location ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct InternalWoNo,InternalWoDate from T001_ToolBomHD where 1=1 ";
                            }
                            SW.SWComSearch(StrSql, "", "InternalWoNo", "Internal WoDate", this, "where", "Internal WoNo", "Internal WoDate", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "GrnPendGateInward")
                    {
                        StrSql = "SELECT distinct a.VendorCode,b.CustomerName,a.VendorType FROM ViwPndGateIneard a,ViwAllVendors b Where a.VendorCode=b.CustomerCode and a.InwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "a.VendorCode", "b.CustomerName", this, "where", "Vendor Code", "Vendor Name", "Desc", "VendorType", "Vendor Type", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "PurchaseBillVoucher")
                    {
                        StrSql = "SELECT distinct a.VoucherNo,a.VoucherDate,a.PartyCode,a.PartyName FROM Tbl_PurchaseBillHd A where a.VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "a.PartyCode", "Supplier Code", "a.PartyName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "MDAREPORT")
                    {
                        StrSql = "SELECT distinct a.EntryNo,a.EntryDate FROM Tbl_MatdisAdviceHd A where a.EntryDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "a.EntryNo", "a.EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }


                    //else if (MdlAuto.StrReportVar == "SchVsGrn")
                    //{
                    //    StrSql = "select distinct ItemCode,ItemName,ScheduleDate from ViwSupscheduleAmdRtpNew where ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                    //    SW.SWComSearch(StrSql, "", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}

                    else if (MdlAuto.StrReportVar == "SchVsGrn")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct ItemCode,ItemName,ScheduleDate from ViwSupscheduleAmdRtpNew  where Suppliercode ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct ItemCode,ItemName,ScheduleDate from ViwSupscheduleAmdRtpNew  where 1=1";
                            }
                            SW.SWComSearch(StrSql, "", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct Suppliercode,SupplierName from ViwSupscheduleAmdRtpNew where ItemCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct Suppliercode,SupplierName from ViwSupscheduleAmdRtpNew where 1=1 ";
                            }
                            SW.SWComSearch(StrSql, "", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "CustRejPPM")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.CustomerCode,a.CustomerName from Tbl_InvoiceHd1 a, Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo and b.Partcode ='" + txtBased.Text + "' and a.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.CustomerCode,a.CustomerName from Tbl_InvoiceHd1 a, Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo and a.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct b.PartCode,b.PartName from Tbl_InvoiceHd1 a, Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo and a.customercode ='" + txtOption.Text + "' and a.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct b.PartCode,b.PartName from Tbl_InvoiceHd1 a, Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo and a.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "PartCode", "PartName", this, "where", "Part Code", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }








                    else if (MdlAuto.StrReportVar == "Receipt")
                    {
                        StrSql = "SELECT distinct ReceiptNo,ReceiptDate FROM Tbl_ReceiptHd where ReceiptDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "ReceiptNo", "ReceiptDate", this, "where", "Receipt No", "Receipt Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Payment")
                    {
                        StrSql = "SELECT distinct PaymentNo,PaymentDate FROM Tbl_PaymentHd where PaymentDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "PaymentNo", "PaymentDate", this, "where", "Payment No", "Payment Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CustomerEnquiry")
                    {
                        StrSql = " SELECT distinct a.EnquiryNo,Convert(Date,a.EnquiryDate) as EnquiryDate  FROM Tbl_EnquiryHD a,Tbl_EnquiryDt b where a.EnquiryNo=b.EnquiryNo and  a.EnquiryDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "a.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "ItemLedger")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from ViwItemStkTrans a,Tbl_Location b where  a.LocationCode=b.LocationCode and  a.ItemCode ='" + txtBased.Text + "' and  a.TransDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from ViwItemStkTrans a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.TransDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = " select distinct b.ItemCode,a.ItemName  from Tbl_ItemHd a,ViwItemStkTrans b where a.ItemCode=b.ItemCode and b.LocationCode= '" + txtOption.Text + "'  and b.TransDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct b.ItemCode,a.ItemName  from Tbl_ItemHd a,ViwItemStkTrans b  where a.ItemCode=b.ItemCode  and b.TransDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "b.itemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "DC")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct  a.LocCode,b.LocationName from Tbl_DcHd a,Tbl_Location b where a.LocCode=b.LocationCode and DCNo= '" + txtBased.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and DCDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select   distinct a.LocCode,b.LocationName from Tbl_DcHd a,Tbl_Location b where a.LocCode=b.LocationCode and  AccYear='" + MdlAuto.StrAccYear + "' and DCDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct DCNo,DCDt,CustName  from Tbl_DcHd  where  LocCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and DCDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct DCNo,DCDt,CustName  from Tbl_DcHd where  AccYear='" + MdlAuto.StrAccYear + "' and DCDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "DCNo", "DCDt", this, "where", "Dc No", "Dc Date", "Desc", "CustName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "SalesRet")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct LocationCode,LocationName from tbl_salesreturnHd  where   AccYear='" + MdlAuto.StrAccYear + "' and SalesReturnNo ='" + txtBased.Text + "' and  SalesReturnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct LocationCode,LocationName from tbl_salesreturnHd where  AccYear='" + MdlAuto.StrAccYear + "' and SalesReturnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {

                                StrSql = "select distinct b.SalesReturnNo,b.SalesReturnDate,b.CustomerCode,a.CustomerName  from tbl_salesreturnHd b left join ViwAllVendors a on a.CustomerCode=b.CustomerCode where b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.SalesReturnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                            }
                            else
                            {

                                StrSql = " select distinct b.SalesReturnNo,b.SalesReturnDate,b.CustomerCode,a.CustomerName  from tbl_salesreturnHd b left join ViwAllVendors a on a.CustomerCode=b.CustomerCode where  b.AccYear='" + MdlAuto.StrAccYear + "' and b.SalesReturnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                            }
                            SW.SWComSearch(StrSql, "", "b.SalesReturnNo", "b.SalesReturnDate", this, "where", "SalesReturn No", "SalesReturn Date", "Desc", "b.CustomerCode", "Customer Code", "a.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }



                    else if (MdlAuto.StrReportVar == "PartLedger")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from ViwPartStkTrans a,Tbl_Location b where  a.LocationCode=b.LocationCode and  a.ItemCode ='" + txtBased.Text + "' and  a.TransDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from ViwPartStkTrans a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.TransDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = " select distinct a.ItemCode,a.ItemName  from  ViwPartStkTrans a  where a.LocationCode= '" + txtOption.Text + "'  and a.TransDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.ItemCode,a.ItemName  from ViwPartStkTrans a  where a.TransDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.itemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "WeeklySplit")
                    {
                        if (txtBased.Text != "")
                        {
                            StrSql = "SELECT DISTINCT O.EmployeeCode, E.EmployeeName " +
                                "FROM OTCalculationHD O " +
                                "LEFT JOIN Tbl_EmployeeMaster E ON O.EmployeeCode = E.EmployeeCode " +
                                "ORDER BY O.EmployeeCode";
                        }
                    }


                    else if (MdlAuto.StrReportVar == "SubConLedger")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.ScCode,b.PartyName from ViwScStkTrans a,Tbl_VendorHd b where  a.ScCode=b.PartyCode and  a.ItemCode ='" + txtBased.Text + "' and  a.TransDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.PartyName from ViwSCStkTrans a,Tbl_VendorHd b where  a.ScCode=b.PartyCode and a.TransDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.SCCode", "b.PartyName", this, "where", "Subcontractor Code", "Subcontractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = " select distinct a.ItemCode,a.ItemName  from  ViwSCStkTrans a  where a.LocationCode= '" + txtOption.Text + "'  and a.TransDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.ItemCode,a.ItemName  from ViwSCStkTrans a  where a.TransDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.itemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "SCPOAMdRpt")
                    {

                         String Approvepo = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");

                         if (Approvepo == "Yes")
                         {

                             if (Convert.ToInt32(strOptBase) == 0)
                             {
                                 if (txtBased.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where  a.Status='Approved' and a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where  a.Status='Approved' and a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SCCode='" + txtBased.Text + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where  a.Status='Approved' and a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SCCode='" + txtBased.Text + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where  a.Status='Approved' and a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "'";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 1)
                             {
                                 if (txtOption.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where a.Status='Approved' and  a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where  a.Status='Approved' and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where  a.Status='Approved' and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where  a.Status='Approved' and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "b.SCCode", "b.SCName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 2)
                             {
                                 if (txtOption.Text == "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct  b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and b.SCCode='" + txtBased.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct  b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'  and b.SCCode='" + txtBased.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "b.PONo", "b.PODt", this, "where", "SubConPO No", "SubConPO Date", "Desc", "a.SubConPoAmdNo", "SubContractorPo No", "a.SubConPoAmdDate", "SubContractorPo Date", "", "", "", "", "", "", "", 0, "");
                             }
                         }
                         else
                         {
                             if (Convert.ToInt32(strOptBase) == 0)
                             {
                                 if (txtBased.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SCCode='" + txtBased.Text + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SCCode='" + txtBased.Text + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "'";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 1)
                             {
                                 if (txtOption.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "b.SCCode", "b.SCName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 2)
                             {
                                 if (txtOption.Text == "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct  b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and b.SCCode='" + txtBased.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct  b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'  and b.SCCode='" + txtBased.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "b.PONo", "b.PODt", this, "where", "SubConPO No", "SubConPO Date", "Desc", "a.SubConPoAmdNo", "SubContractorPo No", "a.SubConPoAmdDate", "SubContractorPo Date", "", "", "", "", "", "", "", 0, "");
                             }
                         }
                        //if (Convert.ToInt32(strOptBase) == 0)
                        //{
                        //    if (txtBased.Text != "")
                        //    {
                        //        StrSql = "select distinct a.Locationcode,b.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where a.LocationCode=b.LocationCode and  a.SubConPoAmdNo ='" + txtBased.Text + "' and  a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct a.Locationcode,b.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "a.Locationcode", "b.Locationcode", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                        //else if (Convert.ToInt32(strOptBase) == 1)
                        //{
                        //    if (txtOption.Text != "")
                        //    {
                        //        StrSql = " select a.SubConPoAmdNo,a.SubConPoAmdDate,a.PONO,b.SCName from Tbl_SubConPoAmdHD a,Tbl_SCPOHd b where a.PONo=b.PONo  and a.LocationCode= '" + txtOption.Text + "'  and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "sselect a.SubConPoAmdNo,a.SubConPoAmdDate,a.PONO,b.SCName from Tbl_SubConPoAmdHD a,Tbl_SCPOHd b where a.PONo=b.PONo  and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "a.SubConPoAmdNo", "a.SubConPoAmdDate", this, "where", "SubConPo AmdNo", "SubConPoAmd Date", "Desc", "a.PONO", "PONO", "b.SCName", "SC Name", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                    }


                    //else if (MdlAuto.StrReportVar == "InvoiceRet")
                    //{
                    //    if (Convert.ToInt32(strOptBase) == 0)
                    //    {
                    //        if (txtBased.Text != "")
                    //        {
                    //            StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                    //        }
                    //        else
                    //        {
                    //            StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                    //        }
                    //        SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        return;
                    //    }
                    //    else if (Convert.ToInt32(strOptBase) == 1)
                    //    {
                    //        if (txtOption.Text != "")
                    //        {
                    //            // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                    //            StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                    //        }
                    //        else
                    //        {
                    //            //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                    //            StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails  where   AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                    //        }
                    //        SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                    //        return;
                    //    }
                    //}
                    else if (MdlAuto.StrReportVar == "InvoiceRet")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (CmbAccountYear.SelectedIndex == -1)
                            {
                                if (txtBased.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                }
                                else
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                }
                            }
                            else if (CmbAccountYear.Text == "Manufacturing")
                            {
                                if (txtBased.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Manufacturing'";
                                }
                                else
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'and InvoiceType='Manufacturing' ";
                                }
                            }

                            else if (CmbAccountYear.Text == "Scrap")
                            {
                                if (txtBased.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Scrap'";
                                }
                                else
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'and InvoiceType='Scrap' ";
                                }
                            }
                            else if (CmbAccountYear.Text == "Labour")
                            {
                                if (txtBased.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Labour'";
                                }
                                else
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Labour'";
                                }
                            }

                            else if (CmbAccountYear.Text == "General")
                            {
                                if (txtBased.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='General'";
                                }
                                else
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='General'";
                                }
                            }
                            else if (CmbAccountYear.Text == "Supplementry")
                            {
                                if (txtBased.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Supplementry'";
                                }
                                else
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Supplementry'";
                                }
                            }
                            else if (CmbAccountYear.Text == "PerformaInvoice")
                            {
                                if (txtBased.Text != "")
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and ChkProforma='1'";
                                }
                                else
                                {
                                    StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and  ChkProforma='1'";
                                }
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;


                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (CmbAccountYear.SelectedIndex == -1)
                            {
                                if (txtOption.Text != "")
                                {
                                    // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                                }
                                else
                                {
                                    //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails  where   AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                                }

                            }
                            else if (CmbAccountYear.Text == "Manufacturing")
                            {
                                if (txtOption.Text != "")
                                {
                                    // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Manufacturing' ";

                                }
                                else
                                {
                                    //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails  where   AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Manufacturing'";

                                }
                            }

                            else if (CmbAccountYear.Text == "Scrap")
                            {
                                if (txtOption.Text != "")
                                {
                                    // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Scrap' ";

                                }
                                else
                                {
                                    //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails  where   AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Scrap'";

                                }
                            }


                            else if (CmbAccountYear.Text == "Labour")
                            {
                                if (txtOption.Text != "")
                                {
                                    // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Labour'";

                                }
                                else
                                {
                                    //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails  where   AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Labour'";

                                }
                            }
                            else if (CmbAccountYear.Text == "General")
                            {
                                if (txtOption.Text != "")
                                {
                                    // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='General'";

                                }
                                else
                                {
                                    //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails  where   AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='General'";

                                }
                            }

                            else if (CmbAccountYear.Text == "Supplementry")
                            {
                                if (txtOption.Text != "")
                                {
                                    // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Supplementry'";

                                }
                                else
                                {
                                    //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails  where   AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and InvoiceType='Supplementry'";

                                }
                            }
                            else if (CmbAccountYear.Text == "PerformaInvoice")
                            {
                                if (txtOption.Text != "")
                                {
                                    // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and ChkProforma='1'";

                                }
                                else
                                {
                                    //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                    StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails  where   AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and ChkProforma='1'";

                                }
                            }
                            SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "ExportInvoice")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ExportInvHd a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and ExportInvoiceNo ='" + txtBased.Text + "' and  ExportInvoiceDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ExportInvHd a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and ExportInvoiceDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = "select distinct ExportInvoiceNo,ExportInvoiceDt,CustomerCode,CustomerName,InvoiceType  from Tbl_ExportInvHd where Cancel=0 and LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and ExportInvoiceDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                            }
                            else
                            {
                                //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = " select distinct ExportInvoiceNo,ExportInvoiceDt,CustomerCode,CustomerName,InvoiceType  from Tbl_ExportInvHd  where  Cancel=0 and  AccYear='" + MdlAuto.StrAccYear + "' and ExportInvoiceDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                            }
                            SW.SWComSearch(StrSql, "", "ExportInvoiceNo", "ExportInvoiceDt", this, "where", "ExportInvoice No", "ExportInvoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "ExportPackingInvoice")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ExportInvHd a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and ExportInvoiceNo ='" + txtBased.Text + "' and  ExportInvoiceDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ExportInvHd a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' and ExportInvoiceDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = "select distinct ExportInvoiceNo,ExportInvoiceDt,CustomerCode,CustomerName,InvoiceType  from Tbl_ExportInvHd where Cancel=0 and LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and ExportInvoiceDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                            }
                            else
                            {
                                //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = " select distinct ExportInvoiceNo,ExportInvoiceDt,CustomerCode,CustomerName,InvoiceType  from Tbl_ExportInvHd  where  Cancel=0 and AccYear='" + MdlAuto.StrAccYear + "' and ExportInvoiceDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                            }
                            SW.SWComSearch(StrSql, "", "ExportInvoiceNo", "ExportInvoiceDt", this, "where", "ExportInvoice No", "ExportInvoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }




                    else if (MdlAuto.StrReportVar == "CustomerWO")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_CustPo1Hd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.WoNo ='" + txtBased.Text + "' and a.WoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_CustPo1Hd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.WoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct WoNo,WoDate,CustomerCode,ContractType,SalesType from Tbl_CustPo1Hd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and WoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = " select distinct WoNo,WoDate,CustomerCode,ContractType,SalesType from Tbl_CustPo1Hd where AccYear='" + MdlAuto.StrAccYear + "' and WoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "WoNo", "WoDate", this, "where", "Work Order No", "Work Order Date", "Desc", "CustomerCode", "Customer Code", "ContractType", "Contract Type", "SalesType", "Sales Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "OrderAcceptance")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_OrderAcceptance a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.OrderNo ='" + txtBased.Text + "' and a.OrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_OrderAcceptance a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.OrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct OrderNo,OrderDate from Tbl_OrderAcceptance where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and OrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = " select distinct OrderNo,OrderDate from Tbl_OrderAcceptance where AccYear='" + MdlAuto.StrAccYear + "' and OrderDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "OrderNo", "OrderDate", this, "where", "Order No", "Order Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "SalesRet")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from tbl_salesreturnHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.SalesReturnNo ='" + txtBased.Text + "' and a.SalesReturnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from tbl_salesreturnHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.SalesReturnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct SalesReturnNo,SalesReturnDate from tbl_salesreturnHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and SalesReturnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = " select distinct SalesReturnNo,SalesReturnDate from tbl_salesreturnHd where AccYear='" + MdlAuto.StrAccYear + "' and SalesReturnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SalesReturnNo", "SalesReturnDate", this, "where", "SalesReturn No", "SalesReturn Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "Despatch Plan")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.PlanNo,a.PlanDate from Tbl_DespatchPlanHd a where a.AccYear='" + MdlAuto.StrAccYear + "' and a.PlanNo ='" + txtBased.Text + "' and a.PlanDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.PlanNo,a.PlanDate from Tbl_DespatchPlanHd a  where  a.AccYear='" + MdlAuto.StrAccYear + "' and a.PlanDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.PlanNo", "a.PlanDate", this, "where", "Plan No", "Plan Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct CustomerCode,CustomerName from Tbl_DespatchPlanHd where PlanNo= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and PlanDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = " select distinct CustomerCode,CustomerName  from Tbl_DespatchPlanHd where AccYear='" + MdlAuto.StrAccYear + "' and PlanDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "CustomerWOAmd")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_WoAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.WoAmendmentNo ='" + txtBased.Text + "' and a.AmendmentDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_WoAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.AmendmentDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct WoAmendmentNo,AmendmentDate,CustomerCode,ContractType,SalesType from Tbl_WoAmdHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and AmendmentDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = " select distinct WoAmendmentNo,AmendmentDate,CustomerCode,ContractType,SalesType from Tbl_WoAmdHd where AccYear='" + MdlAuto.StrAccYear + "' and AmendmentDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "WoAmendmentNo", "AmendmentDate", this, "where", "Work Order Amendment No", "Work Order Amendment Date", "Desc", "CustomerCode", "Customer Code", "ContractType", "Contract Type", "SalesType", "Sales Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "CustomerSch")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_SchMonthHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.MonthSchNo ='" + txtBased.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_SchMonthHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct MonthSchNo,ScheduleDate,CustomerCode from Tbl_SchMonthHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = " select distinct MonthSchNo,ScheduleDate,CustomerCode from Tbl_SchMonthHd where AccYear='" + MdlAuto.StrAccYear + "' and ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "MonthSchNo", "ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "CustomerCode", "Customer Code", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "CustomerSchAmd")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_SchAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.SchAmendmentNo ='" + txtBased.Text + "' and a.AmendmentDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_SchAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.SchAmendmentNo between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct SchAmendmentNo,AmendmentDate,CustomerCode from Tbl_SchAmdHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and AmendmentDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = " select distinct SchAmendmentNo,AmendmentDate,CustomerCode from Tbl_SchAmdHd where AccYear='" + MdlAuto.StrAccYear + "' and AmendmentDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SchAmendmentNo", "AmendmentDate", this, "where", "Schedule Amendment No", "Schedule Amendment Date", "Desc", "CustomerCode", "Customer Code", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    //else if (MdlAuto.StrReportVar == "SubConSch")
                    //{
                    //    StrSql = "SELECT  ScheduleNo,ScheduleDate FROM Tbl_SubConSchHd where ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                    //    SW.SWComSearch(StrSql, "", "ScheduleNo", "ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}

                    //else if (MdlAuto.StrReportVar == "SubConSch")
                    //{
                    //    StrSql = "SELECT  ScheduleNo,ScheduleDate FROM Tbl_SubConSchHd where ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                    //    SW.SWComSearch(StrSql, "", "ScheduleNo", "ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}
                    else if (MdlAuto.StrReportVar == "SubConSch")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode and a.ScheduleNo='" + txtBased.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode  and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "A.SubContractCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo  and a.SubContractCode='" + txtOption.Text + "' and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo   and a.ScheduleDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "PrdEntSum")
                    {
                        StrSql = "SELECT distinct PartNo,PartName FROM ViwProdSummary where ProductionDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "PartNo", "PartName", this, "where", "Product Code", "Product Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "SubGrn")
                    {
                        StrSql = "SELECT  SCGrnNo,SCGrnDate,SubContName FROM Tbl_SCGrnHd where  SCGrnType='"+ CmbAccountYear.Text +"' and  SCGrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "SCGrnNo", "SCGrnDate", this, "where", "SubGrn No", "SubGrn Date", "Desc", "SubContName", "Subcontractor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "RnDSupplierPO")
                    {
                        StrSql = "SELECT PoNo,PoDate,SupCode,PartyName FROM Tbl_RnDPOSupplierHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and PODate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "PoNo", "PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "SupCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "MaterialReturn")
                    {
                        StrSql = "SELECT distinct ReturnNo,ReturnDt,IssueNo FROM Tbl_MatReturnHd where ReturnDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "ReturnNo", "ReturnDt", this, "where", "Return No", "Return Date", "Desc", "IssueNo", "Issue No", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "MaterialReturnInsp")
                    {
                        StrSql = "SELECT distinct A.InspectionNo,A.InspectionDt,A.ReturnNo,B.LocationName FROM Tbl_MatReturnInspHd A,Tbl_Location B where A.LocationCode = B.LocationCode and InspectionDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "A.InspectionNo", "A.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "A.ReturnNo", "Return No", "B.LocationName", "Location", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SupRejQty")
                    {
                        StrSql = "SELECT distinct InspNo,InspDt FROM TBL_SUPPINSPHD  where RejQty >0 and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CashExpenseNO")
                    {
                        StrSql = "SELECT distinct a.CashExpNo,a.CashExpDate FROM Tbl_CashExpenseHd A inner join  Tbl_CashExpenseDt b  on a.CashExpNo=b.CashExpNo and a.CashExpDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "a.CashExpNo", "a.CashExpDate", this, "where", "Cash Expenses No", "Cash Expenses Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SCRejQty")
                    {
                        StrSql = "SELECT distinct InspNo,InspDt FROM Tbl_SCInspHD  where RejctQty >0 and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "BreakDownReport")
                    {
                        StrSql = "select distinct EntryNo,EntryDate  from  Tbl_MacBrDownRequestHd  where 1=1 and EntryDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "BreakDownMaintanceRpt")
                    {
                        StrSql = "select distinct EntryNo,EntryDate  from  Tbl_MBDMaintainanceHD  where 1=1 and EntryDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #region Accounts
                    else if (MdlAuto.StrReportVar == "CashPayment")
                    {
                        StrSql = "SELECT  VoucherNo,VoucherDate FROM Tbl_CashPaymentHt where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SystemJV")
                    {
                        StrSql = "Select VoucherNo,VoucherDate from Tbl_SystemJV where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "AssetJournal")
                    {
                        StrSql = "SELECT  VoucherNo,VoucherDate FROM Tbl_PurchaseBillCapHd where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "PurchesBill")
                    {
                        StrSql = "SELECT  VoucherNo,VoucherDate FROM Tbl_PurchaseBillHd where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "OTWagesReport")
                    {
                        StrSql = "select distinct a.WorkingLocation, b.LocationName from tbl_employeeMaster a inner join tbl_location b on a.WorkingLocation=b.locationCode";
                        SW.SWComSearch(StrSql, "", "a.WorkingLocation", "b.LocationName", this, "",
                            "Location Code", "Location Name", "asc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Contra")
                    {
                        StrSql = "SELECT  VoucherNo,VoucherDate FROM Tbl_ContraEntry where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }



                    if (CmbAccountYear.Text != "")
                    {
                        if (MdlAuto.StrReportVar == "DNote")
                        {
                            if (CmbAccountYear.Text == "Against Ref")
                            {
                                StrSql = "select distinct A.DebitNoteNo,A.DebitNoteDate,A.SupplierCode,A.SupplierName  from Tbl_DebitNoteHt A,Tbl_DebitNoteDt B where A.DebitNoteNo = B.DebitNoteNo and B.AgainstRef = 'Against Ref.' and A.DebitNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                                SW.SWComSearch(StrSql, "", "a.DebitNoteNo", "a.DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "a.SupplierCode", "Party Code", "a.SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                                return;
                            }

                            else if (CmbAccountYear.Text == "New Ref")
                            {
                                StrSql = "select distinct A.DebitNoteNo,A.DebitNoteDate,A.SupplierCode,A.SupplierName  from Tbl_DebitNoteHt A,Tbl_DebitNoteDt B where A.DebitNoteNo = B.DebitNoteNo and B.AgainstRef = 'New Ref.' and A.DebitNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                                SW.SWComSearch(StrSql, "", "a.DebitNoteNo", "a.DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "a.SupplierCode", "Party Code", "a.SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else if (CmbAccountYear.Text == "Supplementary")
                            {
                                StrSql = "select distinct A.DebitNoteNo,A.DebitNoteDate,A.SupplierCode,A.SupplierName  from Tbl_DebitNoteHt A,Tbl_DebitNoteDt B where A.DebitNoteNo = B.DebitNoteNo and B.AgainstRef = 'New Ref.' and a.Type='Supplementary' and A.DebitNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                                SW.SWComSearch(StrSql, "", "a.DebitNoteNo", "a.DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "a.SupplierCode", "Party Code", "a.SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            if (MdlAuto.CompanyName == "RJ")
                            {
                                StrSql = "select distinct A.DebitNoteNo,A.DebitNoteDate,A.SupplierCode,A.SupplierName  from Tbl_DebitNoteHt A,Tbl_DebitNoteDt B where A.DebitNoteNo = B.DebitNoteNo and A.DebitNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                                SW.SWComSearch(StrSql, "", "a.DebitNoteNo", "a.DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "a.SupplierCode", "Party Code", "a.SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }



                    else if (MdlAuto.StrReportVar == "DNoteInvoice")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct SupplierCode,SupplierName  from Tbl_DebitNoteHt where DebitNoteNo ='" + txtBased.Text + "' and DebitNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct SupplierCode,SupplierName  from Tbl_DebitNoteHt  where  DebitNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SupplierCode", "SupplierName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select  Distinct DebitNoteNo,DebitNoteDate,SupplierCode,SupplierName  from Tbl_DebitNoteHt where SupplierCode= '" + txtOption.Text + "'  and DebitNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct DebitNoteNo,DebitNoteDate,SupplierCode,SupplierName from Tbl_DebitNoteHt  where DebitNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "DebitNoteNo", "DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "SupplierCode", "Party Code", "SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    //else if (MdlAuto.StrReportVar == "DNoteInvoice")
                    //{
                    //    StrSql = "select DebitNoteNo,DebitNoteDate,SupplierCode,SupplierName  from Tbl_DebitNoteHt  where  DebitNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                    //    SW.SWComSearch(StrSql, "", "DebitNoteNo", "DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "SupplierCode", "Party Code", "SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}
                    else if (MdlAuto.StrReportVar == "PurchesBillImport")
                    {
                        StrSql = "SELECT  VoucherNo,VoucherDate FROM Tbl_PurBillImporthd where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CNote")
                    {
                        StrSql = "select CreditNoteNo,CreditNoteDate,CustomerCode,CustomerName  from Tbl_CreditNoteHt where   CreditNoteDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "CreditNoteNo", "CreditNoteDate", this, "where", "CreditNote No", "CreditNote Date", "Desc", "CustomerCode", "Party Code", "CustomerName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }


                    else if (MdlAuto.StrReportVar == "CashReceipt")
                    {
                        StrSql = "SELECT  VoucherNo,VoucherDate FROM Tbl_CashReceiptHt where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Bankpayment")
                    {
                        StrSql = "SELECT  VoucherNo,VoucherDate FROM Tbl_BankPaymentHt where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "BankReceipt")
                    {
                        StrSql = "SELECT  VoucherNo,VoucherDate FROM Tbl_BankReceiptHt where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "ExpenseJournal")
                    {
                        StrSql = "SELECT  VoucherNo,VoucherDate FROM Tbl_ExpenseJournalHt where VoucherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "GenJournal")
                    {
                        StrSql = "SELECT  VocherNo,VocherDate FROM Tbl_GeneralJournalHd where VocherDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; ;
                        SW.SWComSearch(StrSql, "", "VocherNo", "VocherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                   #region Payroll
                    if (MdlAuto.StrReportVar == "Attendance")
                    {
                        if (CmbRptType.Text == "Punch Report")
                        {
                            StrSql = "SELECT DISTINCT A.EmployeeCode,B.EmployeeName FROM Tbl_TempEmpAttendanceDet A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode  and A.AttendanceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            SW.SWComSearch(StrSql, "", "A.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (CmbRptType.Text == "Attendance Register")
                        {
                            StrSql = "SELECT DISTINCT EmployeeCode,EmployeeName FROM ViwEmployeeAttendanceDet where AttendanceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            SW.SWComSearch(StrSql, "", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        //else if (CmbRptType.Text == "Employee Attendance")
                        //{
                        //    StrSql = "SELECT DISTINCT A.EmployeeCode,B.EmployeeName,PartyName FROM ViwEmployeeAttendanceDateDet A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode  and A.AttendanceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    SW.SWComSearch(StrSql, "", "A.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}

                        else if (CmbRptType.Text == "Employee Attendance")
                        {
                            StrSql = "SELECT DISTINCT A.EmployeeCode,B.EmployeeName FROM ViwEmployeeAttendanceDateDet A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode  and A.AttendanceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            SW.SWComSearch(StrSql, "", "A.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (MdlAuto.StrReportVar == "BonusDet")
                        {
                            StrSql = "SELECT distinct A.TransactionNo,A.TransactionDate FROM Tbl_BonusHd A,Tbl_BonusDt B where  A.TransactionNo= B.TransactionNo and A.TransactionDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            SW.SWComSearch(StrSql, "", "TransactionNo", "TransactionDate", this, "where", "Transaction No", "Transaction Date", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                       
                    }
                    #endregion

                    #region R&D

                    else if (MdlAuto.StrReportVar == "PurIndent")
                    {
                        StrSql = "SELECT DISTINCT Indent_No,Indent_Dt FROM Tbl_PurIndentHd where Indent_Dt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'"; 
                        SW.SWComSearch(StrSql, "", "Indent_No", "Indent_Dt", this, "where", "Indent No", "Indent Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    #endregion

                    #region Quality

                    else if (MdlAuto.StrReportVar == "CaliEntry")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_CaliEntry a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.EntDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and a.EntryNo='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_CaliEntry a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.EntDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct EntryNo,EntDate from Tbl_CaliEntry where LocationCode= '" + txtOption.Text + "' and EntDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct EntryNo,EntDate from Tbl_CaliEntry where EntDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "EntryNo", "EntDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                          else if (MdlAuto.StrReportVar == "Inspection")
                    {
                   
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if ((txtBased.Text != "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct InspNo,InspDt,GRNNo from TBL_SUPPINSPHD  where  SuppCode ='" + txtBased.Text + "' and ItemCode ='" + TxtBase2.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtBased.Text != "") && (TxtBase2.Text == ""))
                            {
                                StrSql = "select distinct InspNo,InspDt,GRNNo from TBL_SUPPINSPHD  where  SuppCode ='" + txtBased.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtBased.Text == "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct InspNo,InspDt,GRNNo from TBL_SUPPINSPHD  where  ItemCode ='" + TxtBase2.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct InspNo,InspDt,GRNNo from TBL_SUPPINSPHD where InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "GRNNo", "GRN No", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select Distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where b.PartyType='Supplier' and a.SuppCode=b.PartyCode and  a.InspNo ='" + txtOption.Text + "' and a.ItemCode ='" + TxtBase2.Text + "' and a.InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtOption.Text != "") && (TxtBase2.Text == ""))
                            {
                                StrSql = "select Distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where b.PartyType='Supplier' and a.SuppCode=b.PartyCode and  a.InspNo ='" + txtOption.Text + "' and a.InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtOption.Text == "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select Distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where b.PartyType='Supplier' and a.SuppCode=b.PartyCode and  a.ItemCode ='" + TxtBase2.Text + "' and a.InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select Distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where b.PartyType='Supplier' and a.SuppCode=b.PartyCode and a.InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.SuppCode", "a.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if ((txtOption.Text != "") && (txtBased.Text != ""))
                            {
                                StrSql = "select a.ItemCode,b.ItemName from TBL_SUPPINSPHD a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  a.InspNo ='" + txtOption.Text + "' and a.SuppCode ='" + txtBased.Text + "' and a.InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtOption.Text != "") && (txtBased.Text == ""))
                            {
                                StrSql = "select a.ItemCode,b.ItemName from TBL_SUPPINSPHD a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  a.InspNo ='" + txtOption.Text + "' and a.InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtOption.Text == "") && (txtBased.Text != ""))
                            {
                                StrSql = "select a.ItemCode,b.ItemName from TBL_SUPPINSPHD a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  a.SuppCode ='" + txtBased.Text + "' and a.InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select a.ItemCode,b.ItemName from TBL_SUPPINSPHD a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                          }

                    else if (MdlAuto.StrReportVar == "SCInspection")
                    {

                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if ((txtBased.Text != "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select InspNo,InspDt,GRNNo from Tbl_SCInspHD where  SCName ='" + txtBased.Text + "' and ProdName ='" + TxtBase2.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtBased.Text != "") && (TxtBase2.Text == ""))
                            {
                                StrSql = "select InspNo,InspDt,GRNNo from Tbl_SCInspHD  where  SCName ='" + txtBased.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtBased.Text == "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select InspNo,InspDt,GRNNo from Tbl_SCInspHD  where  ProdName ='" + TxtBase2.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select InspNo,InspDt,GRNNo from Tbl_SCInspHD where InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "GRNNo", "GRN No", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct SCName,SCCode from Tbl_SCInspHD where InspNo ='" + txtOption.Text + "' and ProdName ='" + TxtBase2.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtOption.Text != "") && (TxtBase2.Text == ""))
                            {
                                StrSql = "select distinct SCName,SCCode from Tbl_SCInspHD where  InspNo ='" + txtOption.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtOption.Text == "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct SCName,SCCode from Tbl_SCInspHD where  ProdName ='" + TxtBase2.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct SCName,SCCode from Tbl_SCInspHD where InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SCName", "SCCode", this, "where", "Subcontractor Name", "Subcontractor Code", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if ((txtOption.Text != "") && (txtBased.Text != ""))
                            {
                                StrSql = "select distinct ProdName,ProdCode from Tbl_SCInspHD  where InspNo ='" + txtOption.Text + "' and SCName ='" + txtBased.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtOption.Text != "") && (txtBased.Text == ""))
                            {
                                StrSql = "select distinct ProdName,ProdCode from Tbl_SCInspHD where InspNo ='" + txtOption.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else if ((txtOption.Text == "") && (txtBased.Text != ""))
                            {
                                StrSql = "select distinct ProdName,ProdCode from Tbl_SCInspHD where  SCName ='" + txtBased.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct ProdName,ProdCode from Tbl_SCInspHD where InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ProdName", "ProdCode", this, "where", "Item Name", "Item Code", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }

                    else if (MdlAuto.StrReportVar == "InprocessReport")
                    {
                        StrSql = "SELECT distinct InspectionNo,InspectDate FROM Tbl_InpInspHd where  InspectDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "InspectionNo", "InspectDate", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "FinalInspection")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select InspNo,InspDt from Tbl_FinalInspHd where PartNo ='" + txtBased.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select InspNo,InspDt from Tbl_FinalInspHd where InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct a.PartNo,a.PartName,b.CustomerPartNo from Tbl_FinalInspHd a,viwitemalldetails b  where a.PartNo=b.ItemCode and a.InspNo ='" + txtOption.Text + "' and a.InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.PartNo,a.PartName,b.CustomerPartNo from Tbl_FinalInspHd a,viwitemalldetails b  where a.PartNo=b.ItemCode and a.InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "FinalInspection(MB)")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select InspNo,InspDt from Tbl_FinalInspHd where PartNo ='" + txtBased.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select InspNo,InspDt from Tbl_FinalInspHd where InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct PartNo,PartName from Tbl_FinalInspHd where InspNo ='" + txtOption.Text + "' and InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct PartNo,PartName from Tbl_FinalInspHd where InspDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "PartNo", "PartName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "PredisInspection")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select InvoiceNo,InvoiceDate from Tbl_PredisInspHd where PartCode ='" + txtBased.Text + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select InvoiceNo,InvoiceDate from Tbl_PredisInspHd where InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct a.PartCode,b.ItemName from Tbl_PredisInspHd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and InvoiceNo ='" + txtOption.Text + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.PartCode,b.ItemName from Tbl_PredisInspHd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "PartCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    #endregion


                    else if (MdlAuto.StrReportVar == "InvWareHouse")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode  and a.LocationCode  not in('FACT-C001','CORP-C001') and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and  InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.LocationCode  not in('FACT-C001','CORP-C001') and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                //StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.InvoiceNo=b.InvoiceNo and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                            }
                            else
                            {
                                // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.InvoiceNo=b.InvoiceNo and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode not in('FACT-C001','CORP-C001') and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";

                            }
                            SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                  

                    else if (MdlAuto.StrReportVar == "SCDC")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct  a.LocationCode,b.LocationName from Tbl_SCDcHd a,Tbl_Location b where a.LocationCode=b.LocationCode and  a.DCType='" + CmbAccountYear.Text + "'    and DesMemoNo= '" + txtBased.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and DesMemoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select   distinct a.LocationCode,b.LocationName from Tbl_SCDcHd a,Tbl_Location b where a.LocationCode=b.LocationCode and  a.DCType='" + CmbAccountYear.Text + "' and   AccYear='" + MdlAuto.StrAccYear + "' and DesMemoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (MdlAuto.UNAPPROVEDVENDOR == "1")
                            {
                                
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct DesMemoNo,DesMemoDate from Tbl_SCDcHd  where  DCType='" + CmbAccountYear.Text + "' and LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and DesMemoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct DesMemoNo,DesMemoDate from Tbl_SCDcHd where   DCType='" + CmbAccountYear.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and DesMemoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "DesMemoNo", "DesMemoDate", this, "where", "Dc No", "Dc Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                            }
                            else 
                            {

                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct DesMemoNo,DesMemoDate,SubContName  from Tbl_SCDcHd  where  DCType='" + CmbAccountYear.Text + "' and LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and DesMemoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct DesMemoNo,DesMemoDate,SubContName  from Tbl_SCDcHd where   DCType='" + CmbAccountYear.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and DesMemoDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "DesMemoNo", "DesMemoDate", this, "where", "Dc No", "Dc Date", "Desc", "SubContName", "SubContractor Name", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        }
                    }

                    else if (MdlAuto.StrReportVar == "STOutward")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_STOutwardHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.OutwardNo= '" + txtBased.Text + "' and a.AccYear='" + MdlAuto.StrAccYear + "' and a.OutwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_STOutwardHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.OutwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct OutwardNo,OutwardDate from Tbl_STOutwardHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' and OutwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct OutwardNo,OutwardDate from Tbl_STOutwardHd where AccYear='" + MdlAuto.StrAccYear + "' and OutwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "OutwardNo", "OutwardDate", this, "where", "Outward No", "Outward Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "SCPORpt")
                    {
                           String Approvepo = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");

                           if (Approvepo == "Yes")
                           {
                               if (Convert.ToInt32(strOptBase) == 0)
                               {
                                   if (txtBased.Text == "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                   }
                                   else if (txtBased.Text != "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SCCode='" + txtBased.Text + "'";
                                   }
                                   else if (txtBased.Text != "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SCCode='" + txtBased.Text + "'and a.PONo='" + TxtBase2.Text + "'";
                                   }
                                   else if (txtBased.Text == "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PONo='" + TxtBase2.Text + "'";
                                   }
                                   SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               }
                               else if (Convert.ToInt32(strOptBase) == 1)
                               {
                                   if (txtOption.Text == "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct a.SCCode,b.PartyName from Tbl_ScPoHd a left join Tbl_VendorHd b on a.SCCode=b.PartyCode where a.Status='Approved' and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                   }
                                   else if (txtOption.Text != "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct a.SCCode,b.PartyName from Tbl_ScPoHd a left join Tbl_VendorHd b on a.SCCode=b.PartyCode where a.Status='Approved' and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                   }
                                   else if (txtOption.Text != "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct a.SCCode,b.PartyName from Tbl_ScPoHd a left join Tbl_VendorHd b on a.SCCode=b.PartyCode where a.Status='Approved' and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.PONo='" + TxtBase2.Text + "' ";
                                   }
                                   else if (txtOption.Text == "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct a.SCCode,b.PartyName from Tbl_ScPoHd a left join Tbl_VendorHd b on a.SCCode=b.PartyCode where a.Status='Approved' and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PONo='" + TxtBase2.Text + "' ";
                                   }
                                   SW.SWComSearch(StrSql, "", "a.SCCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               }
                               else if (Convert.ToInt32(strOptBase) == 2)
                               {
                                   if (txtOption.Text == "" && txtBased.Text == "")
                                   {
                                       StrSql = "select distinct a.PONo,a.PODt from Tbl_ScPoHd a  Where a.Status='Approved' and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' ";
                                   }
                                   else if (txtOption.Text != "" && txtBased.Text == "")
                                   {
                                       StrSql = "select distinct a.PONo,a.PODt from Tbl_ScPoHd a  Where a.Status='Approved' and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                   }
                                   else if (txtOption.Text != "" && txtBased.Text != "")
                                   {
                                       StrSql = "select distinct a.PONo,a.PODt from Tbl_ScPoHd a  Where a.Status='Approved' and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.SCCode='" + txtBased.Text + "' ";
                                   }
                                   else if (txtOption.Text == "" && txtBased.Text != "")
                                   {
                                       StrSql = "select distinct a.PONo,a.PODt from Tbl_ScPoHd a  Where a.Status='Approved' and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SCCode='" + txtBased.Text + "' ";
                                   }
                                   SW.SWComSearch(StrSql, "", "a.PoNo", "a.PODt", this, "where", "PurchaseOrder No", "PurchaseOrder Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               }
                           }
                           else
                           {

                               if (Convert.ToInt32(strOptBase) == 0)
                               {
                                   if (txtBased.Text == "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                   }
                                   else if (txtBased.Text != "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SCCode='" + txtBased.Text + "'";
                                   }
                                   else if (txtBased.Text != "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and a.SCCode='" + txtBased.Text + "'and a.PONo='" + TxtBase2.Text + "'";
                                   }
                                   else if (txtBased.Text == "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PONo='" + TxtBase2.Text + "'";
                                   }
                                   SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               }
                               else if (Convert.ToInt32(strOptBase) == 1)
                               {
                                   if (txtOption.Text == "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct a.SCCode,b.PartyName from Tbl_ScPoHd a left join Tbl_VendorHd b on a.SCCode=b.PartyCode where a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                   }
                                   else if (txtOption.Text != "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct a.SCCode,b.PartyName from Tbl_ScPoHd a left join Tbl_VendorHd b on a.SCCode=b.PartyCode where a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                   }
                                   else if (txtOption.Text != "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct a.SCCode,b.PartyName from Tbl_ScPoHd a left join Tbl_VendorHd b on a.SCCode=b.PartyCode where a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.PONo='" + TxtBase2.Text + "' ";
                                   }
                                   else if (txtOption.Text == "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct a.SCCode,b.PartyName from Tbl_ScPoHd a left join Tbl_VendorHd b on a.SCCode=b.PartyCode where a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.PONo='" + TxtBase2.Text + "' ";
                                   }
                                   SW.SWComSearch(StrSql, "", "a.SCCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               }
                               else if (Convert.ToInt32(strOptBase) == 2)
                               {
                                   if (txtOption.Text == "" && txtBased.Text == "")
                                   {
                                       StrSql = "select distinct a.PONo,a.PODt from Tbl_ScPoHd a  Where a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' ";
                                   }
                                   else if (txtOption.Text != "" && txtBased.Text == "")
                                   {
                                       StrSql = "select distinct a.PONo,a.PODt from Tbl_ScPoHd a  Where a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                                   }
                                   else if (txtOption.Text != "" && txtBased.Text != "")
                                   {
                                       StrSql = "select distinct a.PONo,a.PODt from Tbl_ScPoHd a  Where a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.SCCode='" + txtBased.Text + "' ";
                                   }
                                   else if (txtOption.Text == "" && txtBased.Text != "")
                                   {
                                       StrSql = "select distinct a.PONo,a.PODt from Tbl_ScPoHd a  Where a.PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SCCode='" + txtBased.Text + "' ";
                                   }
                                   SW.SWComSearch(StrSql, "", "a.PoNo", "a.PODt", this, "where", "PurchaseOrder No", "PurchaseOrder Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               }


                           }

                        //if (Convert.ToInt32(strOptBase) == 0)
                        //{
                        //    if (txtBased.Text != "")
                        //    {
                        //        StrSql = "select  distinct a.LocationCode,b.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.LocationCode=b.LocationCode  and PoNo= '" + txtBased.Text + "' and AccYr='" + MdlAuto.StrAccYear + "' and PODt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select  distinct a.LocationCode,b.LocationName from Tbl_SCPOHd a,Tbl_Location b where a.LocationCode=b.LocationCode and   a.AccYr='" + MdlAuto.StrAccYear + "' and PoDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                        //else if (Convert.ToInt32(strOptBase) == 1)
                        //{
                        //    if (txtOption.Text != "")
                        //    {
                        //        StrSql = "select distinct a.PoNo,a.PODt,b.PartyName  from Tbl_SCPOHd a,Tbl_VendorHd b  where  a.ScCode=b.PartyCode and   b.PartyType in('SubContractor','Both') and  a.LocationCode= '" + txtOption.Text + "' and a.AccYr='" + MdlAuto.StrAccYear + "' and a.PoDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct a.PoNo,a.PODt,b.PartyName  from Tbl_SCPOHd a,Tbl_VendorHd b  where   a.ScCode=b.PartyCode and  b.PartyType in('SubContractor','Both') and and a.AccYr='" + MdlAuto.StrAccYear + "' and a.PoDt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "a.PONo", "a.PODt", this, "where", "PO No", "PO Date", "", "b.PartyName", "SubContractor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                    }
                          else if (MdlAuto.StrReportVar == "JobcardOperation")
                    {
                         if (Convert.ToInt32(strOptBase) == 0)
                               {
                                   if (txtBased.Text == "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct JobCardNo from viwjobarddrawing where JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                   }
                                   else if (txtBased.Text != "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct JobCardNo from viwjobarddrawing where JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and ItemCode='" + txtBased.Text + "'";
                                   }
                                   else if (txtBased.Text != "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct JobCardNo from viwjobarddrawing where JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and ItemCode='" + txtBased.Text + "'and OpCode='" + TxtBase2.Text + "'";
                                   }
                                   else if (txtBased.Text == "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct JobCardNo from viwjobarddrawing where JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and OpCode='" + TxtBase2.Text + "'";
                                   }
                                   SW.SWComSearch(StrSql, "", "JobCardNo", "", this, "where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               }
                               else if (Convert.ToInt32(strOptBase) == 1)
                               {
                                   if (txtOption.Text == "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing where JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                                   }
                                   else if (txtOption.Text != "" && TxtBase2.Text == "")
                                   {
                                       StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing where JobCardDate  between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and JobCardNo='" + txtOption.Text + "' ";
                                   }
                                   else if (txtOption.Text != "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing where JobCardDate  between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and JobCardNo='" + txtOption.Text + "'and OpCode='" + TxtBase2.Text + "' ";
                                   }
                                   else if (txtOption.Text == "" && TxtBase2.Text != "")
                                   {
                                       StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing where JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and OpCode='" + TxtBase2.Text + "' ";
                                   }
                                   SW.SWComSearch(StrSql, "", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               }
                               else if (Convert.ToInt32(strOptBase) == 2)
                               {
                                   if (txtOption.Text == "" && txtBased.Text == "")
                                   {
                                       StrSql = "select distinct  OpCode,OperationName from viwjobarddrawing  where JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' ";
                                   }
                                   else if (txtOption.Text != "" && txtBased.Text == "")
                                   {
                                       StrSql = "select distinct  OpCode,OperationName from viwjobarddrawing  where JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and JobCardNo='" + txtOption.Text + "' ";
                                   }
                                   else if (txtOption.Text != "" && txtBased.Text != "")
                                   {
                                       StrSql = "select distinct  OpCode,OperationName from viwjobarddrawing  where JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and JobCardNo='" + txtOption.Text + "'and ItemCode='" + txtBased.Text + "' ";
                                   }
                                   else if (txtOption.Text == "" && txtBased.Text != "")
                                   {
                                       StrSql = "select distinct  OpCode,OperationName from viwjobarddrawing  where JobCardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and ItemCode='" + txtBased.Text + "' ";
                                   }
                                   SW.SWComSearch(StrSql, "", "OpCode", "OperationName", this, "where", "Operation No", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                               }                        

                    }

                    else if (MdlAuto.StrReportVar == "PurIndentRpt")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_PurIndentHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.Indent_No='" + txtBased.Text + "' and a.Accyr='" + MdlAuto.StrAccYear + "' and a.Indent_Dt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_PurIndentHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.Accyr='" + MdlAuto.StrAccYear + "' and a.Indent_Dt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.Indent_No,a.Indent_Dt from Tbl_PurIndentHd a where a.LocationCode='" + txtOption.Text + "' and a.Accyr='" + MdlAuto.StrAccYear + "' and a.Indent_Dt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.Indent_No,a.Indent_Dt from Tbl_PurIndentHd a where a.Accyr='" + MdlAuto.StrAccYear + "' and a.Indent_Dt between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.Indent_No", "a.Indent_Dt", this, "where", "Indent No", "Indent Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "SupplierGRN")
                    {
                        StrSql = "SELECT distinct GrnNo,GrnDate,SupplierCode,SupplierName FROM Tbl_SupGrnHd A where GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "GrnNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "SuppGRNSummary")
                    {
                        StrSql = "SELECT distinct SupplierCode,SupplierName FROM Tbl_SupGrnHd A where GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                        SW.SWComSearch(StrSql, "", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "InwardStock")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct ToLocationCode,b.LocationName from Tbl_StockInwardNoteHd a,Tbl_Location b where a.LocationCode=b.LocationCode and StockInwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct ToLocationCode,b.LocationName from Tbl_StockInwardNoteHd a,Tbl_Location b where a.LocationCode=b.LocationCode and StockInwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ToLocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.ItemCode,b.ItemName  from Tbl_StockInwardNoteDt a, Tbl_ItemHd b,Tbl_StockInwardNoteHd c where a.ItemCode=b.ItemCode and a.StockInwardNo =c.StockInwardNo and c.ToLocationCode= '" + txtOption.Text + "' and StockInwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.ItemCode,b.ItemName  from Tbl_StockInwardNoteDt a, Tbl_ItemHd b,Tbl_StockInwardNoteHd c where a.ItemCode=b.ItemCode and a.StockInwardNo =c.StockInwardNo and StockInwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "StockTransferInwardNote")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_STInwardHd a,Tbl_Location b where a.LocationCode=b.LocationCode and STInwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_STInwardHd a,Tbl_Location b where a.LocationCode=b.LocationCode and STInwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.RetItemCode,b.ItemName  from Tbl_STInwardDt a, ViwItemAllDetails b,Tbl_STInwardHd c where a.RetItemCode=b.ItemCode and a.STInwardNo =c.STInwardNo and c.LocationCode= '" + txtOption.Text + "' and STInwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.RetItemCode,b.ItemName  from Tbl_STInwardDt a, ViwItemAllDetails b,Tbl_STInwardHd c where a.RetItemCode=b.ItemCode and a.STInwardNo =c.STInwardNo and STInwardDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.RetItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "RetDC")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_RetDcHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.DcDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and a.DcNo='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_RetDcHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.DcDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct DcNo,DcDate,SupplierName from Tbl_RetDcHd where LocationCode= '" + txtOption.Text + "' and DcDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct DcNo,DcDate,SupplierName from Tbl_RetDcHd where DcDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "DcNo", "DcDate", this, "where", "DC No", "DC Date", "Desc", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "RetGRN")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_RetGrnHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and a.GrnNo='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_RetGrnHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct GrnNo,GrnDate,SupplierName from Tbl_RetGrnHd where LocationCode= '" + txtOption.Text + "' and GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct GrnNo,GrnDate,SupplierName from Tbl_RetGrnHd where GrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "GrnNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "FlashReportNew")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct FlashNo,FlashDt from Tbl_FlashSuppRptHd where  1=1 and   TypeN='" + CmbAccountYear.Text + "' and   Accyr='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct FlashNo,FlashDt from Tbl_FlashSuppRptHd where  1=1 and   TypeN='" + CmbAccountYear.Text + "' and   Accyr='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "FlashNo", "FlashDt", this, "where", "Flash No", "Flash Dt", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }

                    else if (MdlAuto.StrReportVar == "ProdReq")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_productionReqHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.ProdRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and a.ProdRequestNo='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_productionReqHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.ProdRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.ProdRequestNo,a.ProdRequestDate,a.SubContCode,b.PartyName from Tbl_productionReqHd a,Tbl_VendorHd b where a.SubContCode=b.PartyCode and a.LocationCode= '" + txtOption.Text + "' and a.ProdRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.ProdRequestNo,a.ProdRequestDate,a.SubContCode,b.PartyName from Tbl_productionReqHd a,Tbl_VendorHd b where a.SubContCode=b.PartyCode and  a.ProdRequestDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ProdRequestNo", "a.ProdRequestDate", this, "where", "Production Request No", "Production Request Date", "Desc", "a.SubContCode", "Subcontractor Code", "b.PartyName", "Subcontractor Name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "SCPOAMdRpt")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and c.SCCode='" + txtBased.Text + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' and c.SCCode='" + txtBased.Text + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where a.LocationCode=b.LocationCode and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct b.SCCode,b.SCName from Tbl_SubConPoAmdHD a left join Tbl_SCPOHd b on a.PONO=b.PONo where a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "b.SCCode", "b.SCName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate from Tbl_SubConPoAmdHD a,Tbl_SCPOHd b  Where a.PONo=b.PONO and a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "' ";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate from Tbl_SubConPoAmdHD a,Tbl_SCPOHd b  Where a.PONo=b.PONO a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "select distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate from Tbl_SubConPoAmdHD a,Tbl_SCPOHd b  Where a.PONo=b.PONO a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.LocationCode='" + txtOption.Text + "'and a.SCCode='" + txtBased.Text + "' ";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "select distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate from Tbl_SubConPoAmdHD a,Tbl_SCPOHd b  Where a.PONo=b.PONO a.SubConPoAmdDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("yyyy/MM/dd") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("yyyy/MM/dd") + "'and a.SCCode='" + txtBased.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "b.PONo", "b.PODt", this, "where", "Po No", "PO date", "Desc", "a.SubConPoAmdNo", "PurchaseOrder No", "a.SubConPoAmdDate", "PurchaseOrder Date", "", "", "", "", "", "", "", 0, "");
                        }
                    }



                    else if (MdlAuto.StrReportVar == "ProdGRN")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_productiongrnhd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.ProductionGrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "' and a.ProductionGrnNo='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_productiongrnhd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.ProductionGrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct ProductionGrnNo,ProductionGrnDate from Tbl_productiongrnhd where LocationCode= '" + txtOption.Text + "' and ProductionGrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            else
                            {
                                StrSql = "select distinct ProductionGrnNo,ProductionGrnDate from Tbl_productiongrnhd where ProductionGrnDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ProductionGrnNo", "ProductionGrnDate", this, "where", "Production GRN No", "production GRN Date", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {

                            if (MdlAuto.StrKeyName != "")
                            {
                                StrSql = "select distinct " + MdlAuto.StrKeyFld + "," + MdlAuto.StrKeyName + " from " + MdlAuto.StrTbName + " where " + MdlAuto.StrDateFld + "  between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "" + MdlAuto.StrKeyFld + "", "" + MdlAuto.StrKeyName + "", this, "where", MdlAuto.StrKeyFldDescription, MdlAuto.StrKeyNameDescription, "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct " + MdlAuto.StrKeyFld + " from " + MdlAuto.StrTbName + " where " + MdlAuto.StrDateFld + "  between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "" + MdlAuto.StrKeyFld + "", "", this, "where", MdlAuto.StrKeyFldDescription, "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }

                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (MdlAuto.strBaseName != "")
                            {
                                StrSql = "select distinct " + MdlAuto.strBaseFld + "," + MdlAuto.strBaseName + " from " + MdlAuto.StrTbName + " where " + MdlAuto.StrDateFld + "  between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "" + MdlAuto.strBaseFld + "", "" + MdlAuto.strBaseName + "", this, "where", MdlAuto.strBaseDescription, MdlAuto.strBaseNamedescription, "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct " + MdlAuto.strBaseFld + " from " + MdlAuto.StrTbName + " where " + MdlAuto.StrDateFld + "  between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "" + MdlAuto.strBaseFld + "", "", this, "where", MdlAuto.strBaseDescription, "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }
                  
                }

                #endregion

                #region Particular Call Search


                else if (OptParticular.Checked == true)  /// Pirticular Based  ------------------------------------------------------------
                {
                    if (MdlAuto.StrReportVar == "RG1")
                    {
                        StrSql = "SELECT distinct ProductCode,ItemName FROM QRG23";
                        SW.SWComSearch(StrSql, "", "ProductCode", "ItemName", this, "where", "Product Code", "Product Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    if (MdlAuto.StrReportVar == "WeeklySplit")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {

                            if (txtOption.Text != "")
                            {
                                StrSql = "SELECT DISTINCT LocationCode FROM vw_weeklyOT_Final4 " +
                                         "WHERE LocationCode = '" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "SELECT DISTINCT LocationCode FROM vw_weeklyOT_Final4 WHERE 1=1";
                            }
                            SW.SWComSearch(StrSql, "", "LocationCode", "", this, "where",
                                           "Location Code", "", "Desc",
                                           "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {

                            if (txtOption.Text != "")
                            {
                                StrSql = "SELECT DISTINCT EmployeeCode FROM vw_weeklyOT_Final4 " +
                                         "WHERE LocationCode = '" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "SELECT DISTINCT EmployeeCode FROM vw_weeklyOT_Final4 WHERE 1=1";
                            }
                            SW.SWComSearch(StrSql, "", "EmployeeCode", "", this, "where",
                                           "Employee Code", "", "desc",
                                           "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                   

                    else if (MdlAuto.StrReportVar == "MaterialReturnInsp")
                    {
                        StrSql = "SELECT distinct A.InspectionNo,A.InspectionDt,A.ReturnNo,B.LocationName FROM Tbl_MatReturnInspHd A,Tbl_Location B where A.LocationCode = B.LocationCode and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "A.InspectionNo", "A.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "A.ReturnNo", "Return No", "B.LocationName", "Location", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                   
                    else if (MdlAuto.StrReportVar == "InstrumentDet")
                    {
                        StrSql = "SELECT distinct InstrumentCode,InstrumentName FROM Tbl_Instrument";
                        SW.SWComSearch(StrSql, "", "InstrumentCode", "InstrumentName", this, "", "Instrument Code ", "Instrument Name ", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                    {
                        StrSql = "SELECT distinct a.ItemCode,b.ItemName from tbl_macchkhd a left join tbl_itemhd b on a.ItemCode = b.itemcode where a.SchType ='" + CmbRptType.Text + "' ";
                        SW.SWComSearch(StrSql, "", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.ItemCode", "Item Code", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Receipt")
                    {
                        StrSql = "SELECT distinct ReceiptNo,ReceiptDate FROM Tbl_ReceiptHd where Accyear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "ReceiptNo", "ReceiptDate", this, "where", "Receipt No", "Receipt Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    //else if (MdlAuto.StrReportVar == "SchVsGrn")
                    //{
                    //    StrSql = "select distinct ItemCode,ItemName,ScheduleDate from ViwSupscheduleAmdRtpNew where 1=1";
                    //    SW.SWComSearch(StrSql, "", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}


                    else if (MdlAuto.StrReportVar == "SchVsGrn")
                    {
                        if (CmbMonth.Text == "")
                        {
                            MessageBox.Show("Month Should Not be Empty");
                            return;
                        }
                        if (TxtYear.Text == "")
                        {
                            MessageBox.Show("Year Should Not be Empty");
                            return;
                        }
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct ItemCode,ItemName,ScheduleDate from ViwSupscheduleAmdRtpNew  where Suppliercode ='" + txtBased.Text + "' and ScheduleMonth ='" + CmbMonth.Text + "' and ScheduleYear='" + TxtYear.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct ItemCode,ItemName,ScheduleDate from ViwSupscheduleAmdRtpNew  where 1=1 and  ScheduleMonth ='" + CmbMonth.Text + "' and ScheduleYear='" + TxtYear.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct Suppliercode,SupplierName from ViwSupscheduleAmdRtpNew where ItemCode ='" + txtOption.Text + "' and ScheduleMonth ='" + CmbMonth.Text + "' and ScheduleYear='" + TxtYear.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct Suppliercode,SupplierName from ViwSupscheduleAmdRtpNew where 1=1 and  ScheduleMonth ='" + CmbMonth.Text + "' and ScheduleYear='" + TxtYear.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "CustRejPPM")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.CustomerCode,a.CustomerName from Tbl_InvoiceHd1 a, Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo and b.Partcode ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.CustomerCode,a.CustomerName from Tbl_InvoiceHd1 a, Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo";
                            }
                            SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct b.PartCode,b.PartName from Tbl_InvoiceHd1 a, Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo and a.customercode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct b.PartCode,b.PartName from Tbl_InvoiceHd1 a, Tbl_InvoiceDt1 b where a.InvoiceNo=b.InvoiceNo ";
                            }
                            SW.SWComSearch(StrSql, "", "PartCode", "PartName", this, "where", "Part Code", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "Payment")
                    {
                        StrSql = "SELECT distinct PaymentNo,PaymentDate FROM Tbl_PaymentHd where Accyear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "PaymentNo", "PaymentDate", this, "where", "Payment No", "Payment Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SupplierLabelRpt")
                    {
                        StrSql = "select Distinct Inspno,Grnno,itemname from grnno where 1=1";
                        SW.SWComSearch(StrSql, "", "Inspno", "Grnno", this, "where", "Insp No", "Grn no", "Desc", "itemname", "Part Name", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "FinalInspLabelRpt")
                    {
                        StrSql = "select InspNo,InspDt,JobCardNo,CustomerPartNo from  finallable";
                        SW.SWComSearch(StrSql, "", "Inspno", "InspDt", this, "where", "Insp No", "Insp Date", "Desc", "JobCardNo", "JobCardNo", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Jobcard Trace")
                    {
                        StrSql = "select JobCardNo,JobCardDate,customerpartno,ItemName from jobtrac where 1=1";
                        SW.SWComSearch(StrSql, "", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "CustomerPartNo", "CustomerPartNo", "ItemName", "ItemName", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "LabelRpt")
                    {
                        StrSql = "select ProductionNo,ProductionDate,CustomerPartNo from PrdScdc a inner join tbl_itemhd b on a.partno=b.itemcode where 1=1";
                        SW.SWComSearch(StrSql, "", "ProductionNo", "ProductionDate", this, "where", "Production No", "Production Date", "Desc", "CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "PurchaseBillVoucher")
                    {
                        StrSql = "SELECT distinct a.VoucherNo,a.VoucherDate,a.PartyCode,a.PartyName FROM Tbl_PurchaseBillHd A where A.AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "a.PartyCode", "Supplier Code", "a.PartyName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "PurchaseBillVoucher")
                    {
                        StrSql = "SELECT distinct a.VoucherNo,a.VoucherDate,a.PartyCode,a.PartyName FROM Tbl_PurchaseBillHd A where A.AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "a.VoucherNo", "a.VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "a.PartyCode", "Supplier Code", "a.PartyName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CustomerEnquiry")
                    {
                        StrSql = " SELECT distinct a.EnquiryNo,Convert(Date,a.EnquiryDate) as EnquiryDate  FROM Tbl_EnquiryHD a,Tbl_EnquiryDt b where a.EnquiryNo=b.EnquiryNo and  a.AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "'";
                        SW.SWComSearch(StrSql, "", "a.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #region Maintanence
                    else if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                    {
                        StrSql = " select a.ItemCode ,ItemName  from tbl_macchkhd a  left join tbl_machinehd b on a.itemcode = b.MachineCode  left join tbl_itemhd c on c.itemcode = a.itemcode where a.SchType ='" + CmbAccountYear.Text + "' ";
                        SW.SWComSearch(StrSql, "", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "BreakDownReport")
                    {
                        StrSql = "select distinct EntryNo,EntryDate from  Tbl_MacBrDownRequestHd where 1=1";
                        SW.SWComSearch(StrSql, "", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "BreakDownMaintanceRpt")
                    {
                        StrSql = "select distinct EntryNo,EntryDate from  Tbl_MBDMaintainanceHD where 1=1";
                        SW.SWComSearch(StrSql, "", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    else if (MdlAuto.StrReportVar == "GaugeDet")
                    {
                        StrSql = "SELECT distinct GaugeCode,GaugeName FROM Tbl_Gauge";
                        SW.SWComSearch(StrSql, "", "GaugeCode", "GaugeName", this, "", "Gauge Code ", "Gauge Name ", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SupRejQty")
                    {
                        StrSql = "SELECT distinct InspNo,InspDt FROM TBL_SUPPINSPHD where RejQty >0 ";
                        SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SCRejQty")
                    {
                        StrSql = "SELECT distinct InspNo,InspDt FROM Tbl_SCInspHD where RejctQty >0 ";
                        SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CashExpenseNO")
                    {
                        StrSql = "select Distinct  a.CashExpNo,a.CashExpDate  from [Tbl_CashExpenseHd]  a inner join  Tbl_CashExpenseDt b  on a.CashExpNo=b.CashExpNo ";
                        SW.SWComSearch(StrSql, "", "a.CashExpNo", "a.CashExpDate", this, "where", "Cash Expenses No", "Cash Expenses Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "MaterialReturn")
                    {
                        StrSql = "SELECT distinct ReturnNo,ReturnDt,IssueNo FROM Tbl_MatReturnHd where 1=1"; ;
                        SW.SWComSearch(StrSql, "", "ReturnNo", "ReturnDt", this, "where", "Return No", "Return Date", "Desc", "IssueNo", "Issue No", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    if (MdlAuto.StrReportVar == "ServicePORpt")
                    {
                      
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ServicePOHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.ServicePoNo ='" + txtBased.Text + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ServicePOHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "SELECT distinct ServicePoNo,ServicePoDate,PartyCode,PartyName FROM Tbl_ServicePOHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "SELECT distinct ServicePoNo,ServicePoDate,PartyCode,PartyName FROM Tbl_ServicePOHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ServicePoNo", "ServicePoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "SupCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }



                    if (MdlAuto.StrReportVar == "ServiceAmdqty")
                    {

                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ServicePOAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.AmendServicePoNo ='" + txtBased.Text + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ServicePOAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "SELECT distinct a.AmendServicePoNo,a.AmendServicePoDate FROM Tbl_ServicePOAmdHd a,Tbl_ServicePOAmdDt b where a.AmendServicePoNo=b.AmendServicePoNo and a.Accyear ='" + MdlAuto.StrAccYear + "' and a.LocationCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "SELECT distinct a.AmendServicePoNo,a.AmendServicePoDate FROM Tbl_ServicePOAmdHd a,Tbl_ServicePOAmdDt b where a.AmendServicePoNo=b.AmendServicePoNo and a.Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "AmendServicePoNo", "AmendServicePoDate", this, "where", "Service PO Amendment", "Service PO Amendment Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }




                    if (MdlAuto.StrReportVar == "ServicePOAmdRpt")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_servicepoamdhd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.AmendServicePoNo ='" + txtBased.Text + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_servicepoamdhd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "SELECT distinct AmendServicePoNo,AmendServicePoDate,PartyCode,PartyName FROM Tbl_servicepoamdhd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "SELECT distinct AmendServicePoNo,AmendServicePoDate,PartyCode,PartyName FROM Tbl_servicepoamdhd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "AmendServicePoNo", "AmendServicePoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "SupCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    if (MdlAuto.StrReportVar == "CustomerQuotation")
                    {
                        StrSql = "Select a.QuotationNo,a.QuotationDate,a.EnquiryNo,a.CustomerCode,b.CustomerName from Tbl_QuotationHd a, Tbl_CustomerHt b where a.CustomerCode=b.CustomerCode  and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "a.QuotationNo", "a.QuotationDate", this, "where", "Quotation No", "Quotation Date", "Desc", "a.EnquiryNo", "Enquiry No", "a.CustomerCode", "Customer Code", "b.CustomerName", "Customer Name", "", "", "", "", "", 0, "");
                        return;
                    }
                    //else if (MdlAuto.StrReportVar == "SubConSch")
                    //{
                    //    StrSql = "SELECT distinct ScheduleNo,ScheduleDate FROM Tbl_SubConSchHd AccYear ='" + MdlAuto.StrAccYear + "'";
                    //    SW.SWComSearch(StrSql, "", "ScheduleNo", "ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}

                    else if (MdlAuto.StrReportVar == "GrnPendGateInward")
                    {
                        StrSql = "SELECT distinct a.VendorCode,b.CustomerName,a.VendorType FROM ViwPndGateIneard a,ViwAllVendors b where a.VendorCode=b.CustomerCode and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "a.VendorCode", "b.CustomerName", this, "where", "Vendor Code", "Vendor Name", "Desc", "a.VendorType", "Vendor Type", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    //else if (MdlAuto.StrReportVar == "MobileHist")
                    //{
                    //    StrSql = "SELECT distinct a.MobileNo,a.EmployeeName,b.DepartmentName FROM Tbl_MobileDetails a,Tbl_DepartmentMaster b where a.DepartmentCode=b.DepartmentCode and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                    //    SW.SWComSearch(StrSql, "", "a.MobileNo", "a.EmployeeName", this, "where", "Mobile Number", "Employee Name", "Desc", "b.DepartmentName", "Department Name", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}

                    else if (MdlAuto.StrReportVar == "SubConSch")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.ScheduleNo ='" + txtBased.Text + "'";
                                SW.SWComSearch(StrSql, "", "a.SubContractCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct a.SubContractCode,b.PartyName from Tbl_SubConPoSchHd a, Tbl_VendorHd b where a.SubContractCode=b.PartyCode and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "a.SubContractCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select  distinct a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo and a.AccYear ='" + MdlAuto.StrAccYear + "' and a.SubContractCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select  distinct a.ScheduleNo,a.ScheduleDate from Tbl_SubConPoSchHd a,Tbl_SCPOHd b where a.PoNo=b.PONo and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ScheduleNo", "a.ScheduleDate", this, "where", "Schedule No", "Schedule Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "OutStandingRemainder" || MdlAuto.StrReportVar == "OutStandingAgeing")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtdtfrom.Text != "")
                            {
                                StrSql = "select Distinct A.CustomerCode,b.CustomerName from Tbl_InvoiceHd1 a,Tbl_customerht b where a.CustomerCode=b.CustomerCode and a.InvoiceDate <='" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select Distinct A.CustomerCode,b.CustomerName from Tbl_InvoiceHd1 a,Tbl_customerht b where a.CustomerCode=b.CustomerCode";
                                SW.SWComSearch(StrSql, "", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select Distinct A.CustomerCode,b.CustomerName from ReceiptPending a,Tbl_customerht b where a.CustomerCode=b.CustomerCode and a.CustomerCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select Distinct A.CustomerCode,b.CustomerName from ReceiptPending a,Tbl_customerht b where a.CustomerCode=b.CustomerCode ";
                            }
                            SW.SWComSearch(StrSql, "", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text != "" && txtdtfrom.Text != "")
                            {
                                StrSql = "select Distinct A.CustomerCode,b.CustomerName from ReceiptPending a,Tbl_customerht b where a.CustomerCode=b.CustomerCode and  a.CustomerCode ='" + txtOption.Text + "'and a.InvoiceDate ='" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "'";
                                SW.SWComSearch(StrSql, "", "a.CustomerCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }
                    else if (MdlAuto.StrReportVar == "SalesRet")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct LocationCode,LocationName from tbl_salesreturnHd  where  AccYear='" + MdlAuto.StrAccYear + "' and SalesReturnNo ='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct LocationCode,LocationName from tbl_salesreturnHd  where  AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                StrSql = "select distinct b.SalesReturnNo,b.SalesReturnDate,b.CustomerCode,a.CustomerName  from tbl_salesreturnHd b left join ViwAllVendors a on a.CustomerCode=b.CustomerCode where b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";

                            }
                            else
                            {
                                // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "'   and  b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                StrSql = "select distinct b.SalesReturnNo,b.SalesReturnDate,b.CustomerCode,a.CustomerName  from tbl_salesreturnHd b left join ViwAllVendors a on a.CustomerCode=b.CustomerCode where b.AccYear='" + MdlAuto.StrAccYear + "' ";

                            }
                            SW.SWComSearch(StrSql, "", "b.SalesReturnNo", "b.SalesReturnDate", this, "where", "Sales ReturnNo", "SalesReturn Date", "Desc", "b.CustomerCode", "Customer Code", "a.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }



                    else if (MdlAuto.StrReportVar == "CostEstimation")
                    {
                        //if (Convert.ToInt32(strOptBase) == 0)
                        //{
                        //    if (txtBased.Text != "")
                        //    {
                        //        StrSql = "select distinct LocationCode,LocationName from tbl_salesreturnHd  where  AccYear='" + MdlAuto.StrAccYear + "' and SalesReturnNo ='" + txtBased.Text + "' ";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct LocationCode,LocationName from tbl_salesreturnHd  where  AccYear='" + MdlAuto.StrAccYear + "' ";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtOption.Text == "")
                            {
                                //// StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                //StrSql = "select distinct b.SalesReturnNo,b.SalesReturnDate,b.CustomerCode,a.CustomerName  from tbl_salesreturnHd b left join ViwAllVendors a on a.CustomerCode=b.CustomerCode where b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";

                                // }
                                //else
                                //{
                                // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "'   and  b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                StrSql = "select distinct CostEstimationNo,CostEstimationDate  from Tbl_CostEstimationHd ";
                                SW.SWComSearch(StrSql, "", "CostEstimationNo", "CostEstimationDate", this, "where", "CostEstimation No", "CostEstimation Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }

                        }
                    }






                    else if (MdlAuto.StrReportVar == "GenMaterialReq")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_GenMatReqHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.RequestNo='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_GenMatReqHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.RequestNo,RequestDate,ItemName from dbo.Tbl_GenMatReqHd a, Tbl_GenMatReqDt b, Tbl_Itemhd c where a.RequestNo=b.RequestNo and b.itemcode=c.itemcode and LocationCode= '" + txtOption.Text + "'  and AccYear= '" + MdlAuto.StrAccYear + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.RequestNo,RequestDate,ItemName from dbo.Tbl_GenMatReqHd a, Tbl_GenMatReqDt b, Tbl_Itemhd c where a.RequestNo=b.RequestNo and b.itemcode=c.itemcode and AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.RequestNo", "RequestDate", this, "where", "Request No", "Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }


                    else if (MdlAuto.StrReportVar == "DC")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocCode,b.LocationName from Tbl_DcHd a,Tbl_Location b where a.LocCode=b.LocationCode  and DCNo= '" + txtBased.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocCode,b.LocationName from Tbl_DcHd a,Tbl_Location b where a.LocCode=b.LocationCode and  AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct DCNo,DCDt,CustName  from Tbl_DcHd  where  LocCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct DCNo,DCDt,CustName  from Tbl_DcHd where  AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "DCNo", "DCDt", this, "where", "Dc No", "Dc Date", "Desc", "CustName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "ItemLedger")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from ViwItemStkTrans a,Tbl_Location b where  a.LocationCode=b.LocationCode and  a.ItemCode ='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from ViwItemStkTrans a,Tbl_Location b where a.LocationCode=b.LocationCode ";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = " select distinct b.ItemCode,a.ItemName  from ViwItemDetails a,ViwItemStkTrans b where a.ItemCode=b.ItemCode and b.LocationCode= '" + txtOption.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct b.ItemCode,a.ItemName  from ViwItemDetails a,ViwItemStkTrans b  where a.ItemCode=b.ItemCode";
                            }
                            SW.SWComSearch(StrSql, "", "b.itemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "PartLedger")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from ViwPartStkTrans a,Tbl_Location b where  a.LocationCode=b.LocationCode and  a.ItemCode ='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from ViwPartStkTrans a,Tbl_Location b where a.LocationCode=b.LocationCode  ";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = " select distinct a.ItemCode,a.ItemName  from ViwPartStkTrans a where  a.LocationCode= '" + txtOption.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.ItemCode,a.ItemName  from ViwPartStkTrans  a where a.ItemCode<>'' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.itemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "SubConLedger")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.ScCode,b.PartyName from ViwSCStkTrans a,Tbl_VendorHd b where a.ScCode=b.PartyCode and  a.ItemCode ='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.SCCode,b.PartyName from ViwSCStkTrans a,Tbl_VendorHd b where a.ScCode=b.PartyCode";
                            }
                            SW.SWComSearch(StrSql, "", "a.ScCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = " select distinct a.ItemCode,a.ItemName  from ViwSCStkTrans a where  a.SCCode= '" + txtOption.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.ItemCode,a.ItemName  from ViwSCStkTrans  a where a.ItemCode<>'' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.itemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "SCPOAMdRpt")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and c.SCCode ='" + txtBased.Text + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and a.SubConPoAmdNo ='" + TxtBase2.Text + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and c.SCCode ='" + txtBased.Text + "' and  a.SubConPoAmdNo ='" + TxtBase2.Text + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "b.SCCode", "b.SCName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and b.SCCode='" + txtBased.Text + "' ";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'  and b.SCCode='" + txtBased.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "b.PONo", "b.PODt", this, "where", "SubContractorPo No", "SubContractorPo Date", "Desc", "a.SubConPoAmdNo", "SubContractorPoAmd No", "a.SubConPoAmdDate", "SubContractorPoAmd Date", "", "", "", "", "", "", "", 0, "");
                        }







                        //if (Convert.ToInt32(strOptBase) == 0)
                        //{
                        //    if (txtBased.Text != "")
                        //    {
                        //        StrSql = "select distinct a.Locationcode,b.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where a.LocationCode=b.LocationCode and  a.SubConPoAmdNo ='" + txtBased.Text + "' ";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct a.Locationcode,b.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b where a.LocationCode=b.LocationCode";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "a.Locationcode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                        //else if (Convert.ToInt32(strOptBase) == 1)
                        //{
                        //    if (txtOption.Text != "")
                        //    {
                        //        StrSql = "select a.SubConPoAmdNo,a.SubConPoAmdDate,a.PONO,b.SCName from Tbl_SubConPoAmdHD a,Tbl_SCPOHd b where a.PONo=b.PONo and  a.LocationCode= '" + txtOption.Text + "' ";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select a.SubConPoAmdNo,a.SubConPoAmdDate,a.PONO,b.SCName from Tbl_SubConPoAmdHD a,Tbl_SCPOHd b where a.PONo=b.PONo  ";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "a.SubConPoAmdNo", "a.SubConPoAmdDate", this, "where", "SubCon PoAmdNo", "SubConPo AmdDate", "Desc", "a.PONO", "PONO", "b.SCName", "SC Name", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                    }


                    //else if (MdlAuto.StrReportVar == "InvoiceRet")
                    //{
                    //    if (Convert.ToInt32(strOptBase) == 0)
                    //    {
                    //        if (txtBased.Text != "")
                    //        {
                    //            StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' ";
                    //        }
                    //        else
                    //        {
                    //            StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                    //        }
                    //        SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //        return;
                    //    }
                    //    else if (Convert.ToInt32(strOptBase) == 1)
                    //    {
                    //        if (txtOption.Text != "")
                    //        {
                    //            // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";
                    //            StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' ";

                    //        }
                    //        else
                    //        {
                    //            // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "'   and  b.AccYear='" + MdlAuto.StrAccYear + "' ";
                    //            StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode  in('FACT-C001','CORP-C001') and AccYear='" + MdlAuto.StrAccYear + "' ";

                    //        }
                    //        SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                    //        return;
                    //    }
                    //}
                    else if (MdlAuto.StrReportVar == "InvoiceRet")
                    {
                        if (CmbAccountYear.SelectedIndex != -1)
                        {
                            if (Convert.ToInt32(strOptBase) == 0)
                            {
                                if (txtBased.Text != "")
                                {
                                    if (CmbAccountYear.Text == "")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' ";
                                    }
                                    else if (CmbAccountYear.Text == "Manufacturing")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and InvoiceType='Manufacturing'";
                                    }
                                    else if (CmbAccountYear.Text == "Labour")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and InvoiceType='Labour'";
                                    }
                                    else if (CmbAccountYear.Text == "Scrap")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and InvoiceType='Scrap'";
                                    }
                                    else if (CmbAccountYear.Text == "Trading")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and InvoiceType='Trading'";
                                    }
                                    else if (CmbAccountYear.Text == "Purchase Return")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and InvoiceType='Purchase Return'";
                                    }
                                    else if (CmbAccountYear.Text == "Supplementry")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and InvoiceType='Supplementry'";
                                    }
                                    else if (CmbAccountYear.Text == "General")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and InvoiceType='General'";
                                    }
                                    else if (CmbAccountYear.Text == "Service")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and InvoiceType='Service'";
                                    }

                                }
                                else
                                {
                                    if (CmbAccountYear.Text == "")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                                    }
                                    else if (CmbAccountYear.Text == "Manufacturing")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Manufacturing' ";
                                    }
                                    else if (CmbAccountYear.Text == "Purchase Return")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Purchase Return' ";
                                    }
                                    else if (CmbAccountYear.Text == "Trading")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Trading' ";
                                    }
                                    else if (CmbAccountYear.Text == "Supplementry")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Supplementry' ";
                                    }
                                    else if (CmbAccountYear.Text == "Service")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Service' ";
                                    }
                                    else if (CmbAccountYear.Text == "Labour")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Labour' ";
                                    }
                                    else if (CmbAccountYear.Text == "General")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='General'";
                                    }
                                    else if (CmbAccountYear.Text == "Scrap")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Scrap' ";
                                    }
                                    else if (CmbAccountYear.Text == "Scrap")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Scrap' ";
                                    }
                                    else if (CmbAccountYear.Text == "PerformaInvoice")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and ChkProforma='1' ";
                                    }
                                }
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else if (Convert.ToInt32(strOptBase) == 1)
                            {
                                if (txtOption.Text != "")
                                {
                                    if (CmbAccountYear.Text == "")
                                    {
                                        // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' ";
                                    }
                                    else if (CmbAccountYear.Text == "Manufacturing")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  and InvoiceType='Manufacturing' ";
                                    }
                                    else if (CmbAccountYear.Text == "Labour")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  and InvoiceType='Labour' ";
                                    }
                                    else if (CmbAccountYear.Text == "Scrap")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  and InvoiceType='Scrap' ";
                                    }
                                    else if (CmbAccountYear.Text == "Purchase Return")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  and InvoiceType='Purchase Return' ";
                                    }
                                    else if (CmbAccountYear.Text == "Trading")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  and InvoiceType='Trading' ";
                                    }

                                    else if (CmbAccountYear.Text == "Supplementry")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  and InvoiceType='Supplementry' ";
                                    }
                                    else if (CmbAccountYear.Text == "General")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  and InvoiceType='General' ";
                                    }

                                    else if (CmbAccountYear.Text == "Service")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  and InvoiceType='Service' ";
                                    }
                                    else if (CmbAccountYear.Text == "PerformaInvoice")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  and ChkProforma='1' ";
                                    }
                                }
                                else
                                {
                                    if (CmbAccountYear.Text == "")
                                    {
                                        // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "'   and  b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' ";
                                    }
                                    else if (CmbAccountYear.Text == "Manufacturing")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Manufacturing' ";
                                    }
                                    else if (CmbAccountYear.Text == "Labour")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Labour' ";
                                    }
                                    else if (CmbAccountYear.Text == "Scrap")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Scrap' ";
                                    }
                                    else if (CmbAccountYear.Text == "Purchase Return")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Purchase Return' ";
                                    }
                                    else if (CmbAccountYear.Text == "Trading")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Trading' ";
                                    }

                                    else if (CmbAccountYear.Text == "Supplementry")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Supplementry' ";
                                    }
                                    else if (CmbAccountYear.Text == "General")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='General' ";
                                    }
                                    else if (CmbAccountYear.Text == "Service")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType='Service' ";
                                    }
                                    else if (CmbAccountYear.Text == "PerformaInvoice")
                                    {
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' and ChkProforma='1'";
                                    }
                                }
                                SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                        else
                        {
                            if (Convert.ToInt32(strOptBase) == 0)
                            {
                                if (CmbAccountYear.Text == "Manufacturing")
                                {
                                    if (txtBased.Text != "")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and InvoiceType= 'Manufacturing' ";
                                    }
                                    else
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType= 'Manufacturing' ";
                                    }
                                }
                                else if (CmbAccountYear.Text == "Scrap")
                                {
                                    if (txtBased.Text != "")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' and InvoiceType= 'Scrap' ";
                                    }
                                    else
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceType= 'Scrap' ";
                                    }
                                }
                                else
                                {
                                    if (txtBased.Text != "")
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "'  ";
                                    }
                                    else
                                    {
                                        StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                                    }
                                }
                                SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else if (Convert.ToInt32(strOptBase) == 1)
                            {
                                if (CmbAccountYear.Text == "Manufacturing")
                                {
                                    if (txtOption.Text != "")
                                    {
                                        // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  ";

                                    }
                                    else
                                    {
                                        // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "'   and  b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' ";

                                    }
                                }

                                else if (CmbAccountYear.Text == "Scrap")
                                {
                                    if (txtOption.Text != "")
                                    {
                                        // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  ";

                                    }
                                    else
                                    {
                                        // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "'   and  b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' ";

                                    }
                                }


                                else
                                {
                                    if (txtOption.Text != "")
                                    {
                                        // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'  ";

                                    }
                                    else
                                    {
                                        // StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "'   and  b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                        StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where 1=1 and AccYear='" + MdlAuto.StrAccYear + "' ";

                                    }
                                }
                                SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                                return;
                            }
                        }

                    }


                    else if (MdlAuto.StrReportVar == "ExportInvoice")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ExportInvHd a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and ExportInvoiceNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ExportInvHd a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = "select distinct ExportInvoiceNo,ExportInvoiceDt,CustomerCode,CustomerName,InvoiceType  from Tbl_ExportInvHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' ";

                            }
                            else
                            {
                                //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = " select distinct ExportInvoiceNo,ExportInvoiceDt,CustomerCode,CustomerName,InvoiceType  from Tbl_ExportInvHd  where   AccYear='" + MdlAuto.StrAccYear + "' ";

                            }
                            SW.SWComSearch(StrSql, "", "ExportInvoiceNo", "ExportInvoiceDt", this, "where", "ExportInvoice No", "ExportInvoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "ExportPackingInvoice")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ExportInvHd a,Tbl_Location b where  a.LocationCode=b.LocationCode   and a.AccYear='" + MdlAuto.StrAccYear + "' and ExportInvoiceNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ExportInvHd a,Tbl_Location b where a.LocationCode=b.LocationCode  and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                // StrSql = " select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = "select distinct ExportInvoiceNo,ExportInvoiceDt,CustomerCode,CustomerName,InvoiceType  from Tbl_ExportInvHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' ";

                            }
                            else
                            {
                                //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,a.CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.CustomerCode and b.LocationCode= '" + txtOption.Text + "'  and b.AccYear='" + MdlAuto.StrAccYear + "' and b.InvoiceDate between '" + Convert.ToDateTime(txtdtfrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(txtdtto.Text).ToString("MM/dd/yyyy") + "'";
                                StrSql = " select distinct ExportInvoiceNo,ExportInvoiceDt,CustomerCode,CustomerName,InvoiceType  from Tbl_ExportInvHd  where   AccYear='" + MdlAuto.StrAccYear + "' ";

                            }
                            SW.SWComSearch(StrSql, "", "ExportInvoiceNo", "ExportInvoiceDt", this, "where", "ExportInvoice No", "ExportInvoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "CustomerWO")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_CustPo1Hd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.WoNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_CustPo1Hd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct WoNo,WoDate,CustomerCode,ContractType,SalesType from Tbl_CustPo1Hd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = " select distinct WoNo,WoDate,CustomerCode,ContractType,SalesType from Tbl_CustPo1Hd where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "WoNo", "WoDate", this, "where", "Work Order No", "Work Order Date", "Desc", "CustomerCode", "Customer Code", "ContractType", "Contract Type", "SalesType", "Sales Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "OrderAcceptance")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_OrderAcceptance a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.OrderNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_OrderAcceptance a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct OrderNo,OrderDate from Tbl_OrderAcceptance where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = " select distinct OrderNo,OrderDate from Tbl_OrderAcceptance where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "OrderNo", "OrderDate", this, "where", "Order No", "Order Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "SalesRet")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from tbl_salesreturnHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.SalesReturnNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from tbl_salesreturnHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct SalesReturnNo,SalesReturnDate from tbl_salesreturnHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = " select distinct SalesReturnNo,SalesReturnDate from tbl_salesreturnHd where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SalesReturnNo", "SalesReturnDate", this, "where", "SalesReturn No", "SalesReturn Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "Despatch Plan")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.PlanNo,a.PlanDate from Tbl_DespatchPlanHd a where a.AccYear='" + MdlAuto.StrAccYear + "' and a.WoNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.PlanNo,a.PlanDate from Tbl_DespatchPlanHd a where a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.PlanNo", "a.PlanDate", this, "where", "Plan No", "Plan Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct CustomerCode,CustomerName  from Tbl_DespatchPlanHd where PlanNo= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = " select distinct CustomerCode,CustomerName from Tbl_DespatchPlanHd where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "CustomerWOAmd")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_WoAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.WoAmendmentNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_WoAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct WoAmendmentNo,AmendmentDate,CustomerCode,ContractType,SalesType from Tbl_WoAmdHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = " select distinct WoAmendmentNo,AmendmentDate,CustomerCode,ContractType,SalesType from Tbl_WoAmdHd where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "WoAmendmentNo", "AmendmentDate", this, "where", "Work Order Amendment No", "Work Order Amendment Date", "Desc", "CustomerCode", "Customer Code", "ContractType", "Contract Type", "SalesType", "Sales Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "CustomerSch")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_SchMonthHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.MonthSchNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_SchMonthHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct MonthSchNo,ScheduleDate,CustomerCode from Tbl_SchMonthHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = " select distinct MonthSchNo,ScheduleDate,CustomerCode from Tbl_SchMonthHd where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "MonthSchNo", "ScheduleDate", this, "where", "Schedule No", "Schedule Date", "Desc", "CustomerCode", "Customer Code", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "CustomerSchAmd")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_SchAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.SchAmendmentNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_SchAmdHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct SchAmendmentNo,AmendmentDate,CustomerCode from Tbl_SchAmdHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = " select distinct SchAmendmentNo,AmendmentDate,CustomerCode from Tbl_SchAmdHd where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SchAmendmentNo", "AmendmentDate", this, "where", "Schedule Amendment No", "Schedule Amendment Date", "Desc", "CustomerCode", "Customer Code", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "PrdEntSum")
                    {
                        StrSql = "SELECT distinct  PartNo,PartName FROM ViwProdSummary where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "'";
                        SW.SWComSearch(StrSql, "", "PartNo", "PartName", this, "where", "Product Code", "Product Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "RnDSupplierPO")
                    {
                        StrSql = "SELECT PoNo,PoDate,PartyCode,PartyName FROM Tbl_RnDPOSupplierHd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.Accyear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "PoNo", "PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Desc", "SupCode", "Party Code", "PartyName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "JobCardDetails")
                    {
                        StrSql = "SELECT distinct a.JobCardNo,a.JobCardDate,a.JobOrderNo,a.ItemCode,b.ItemName,a.ProductType FROM Tbl_JobCard a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  a.AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "'";
                        SW.SWComSearch(StrSql, "", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "a.JobOrderNo", "Production Schedule No", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "a.ProductType", "Type", "", "", "", 0, "");
                        return;
                    }

                    #region Accounts

                    else if (MdlAuto.StrReportVar == "CashPayment")
                    {
                        StrSql = "SELECT distinct VoucherNo,VoucherDate FROM Tbl_CashPaymentHt where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "SystemJV")
                    {
                        StrSql = "Select VoucherNo,VoucherDate from Tbl_SystemJV where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "AssetJournal")
                    {
                        StrSql = "SELECT distinct VoucherNo,VoucherDate FROM Tbl_PurchaseBillCapHd where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "PurchesBill")
                    {
                        StrSql = "SELECT distinct VoucherNo,VoucherDate FROM Tbl_PurchaseBillHd where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Contra")
                    {
                        StrSql = "SELECT distinct VoucherNo,VoucherDate FROM Tbl_ContraEntry where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }





                    if (CmbAccountYear.Text != "")
                    {
                        if (MdlAuto.StrReportVar == "DNote")
                        {
                            if (CmbAccountYear.Text == "Against Ref")
                            {
                                StrSql = "select distinct a.DebitNoteNo,a.DebitNoteDate,a.SupplierCode,a.SupplierName  from Tbl_DebitNoteHt a,Tbl_DebitNoteDt b where a.DebitNoteNo = b.DebitNoteNo and b.AgainstRef = 'Against Ref.' and a.AccountYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "a.DebitNoteNo", "a.DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "a.SupplierCode", "Party Code", "a.SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                                return;
                            }

                            else if (CmbAccountYear.Text == "New Ref")
                            {
                                StrSql = "select distinct a.DebitNoteNo,a.DebitNoteDate,a.SupplierCode,a.SupplierName  from Tbl_DebitNoteHt a,Tbl_DebitNoteDt b where a.DebitNoteNo = b.DebitNoteNo and b.AgainstRef = 'New Ref.' and a.AccountYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "a.DebitNoteNo", "a.DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "a.SupplierCode", "Party Code", "a.SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else if (CmbAccountYear.Text == "Supplementary")
                            {
                                StrSql = "select distinct a.DebitNoteNo,a.DebitNoteDate,a.SupplierCode,a.SupplierName  from Tbl_DebitNoteHt a,Tbl_DebitNoteDt b where a.DebitNoteNo = b.DebitNoteNo and  a.Type='Supplementary' and b.AgainstRef = 'New Ref.' and a.AccountYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "a.DebitNoteNo", "a.DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "a.SupplierCode", "Party Code", "a.SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            if (MdlAuto.CompanyName == "RJ")
                            {
                                StrSql = "select distinct a.DebitNoteNo,a.DebitNoteDate,a.SupplierCode,a.SupplierName  from Tbl_DebitNoteHt a,Tbl_DebitNoteDt b where a.DebitNoteNo = b.DebitNoteNo  and a.AccountYear ='" + MdlAuto.StrAccYear + "'";
                                SW.SWComSearch(StrSql, "", "a.DebitNoteNo", "a.DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "a.SupplierCode", "Party Code", "a.SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }
                    




                    else if (MdlAuto.StrReportVar == "DNoteInvoice")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select Distinct SupplierCode,SupplierName  from Tbl_DebitNoteHt  where DebitNoteNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select Distinct SupplierCode,SupplierName  from Tbl_DebitNoteHt";
                            }
                            SW.SWComSearch(StrSql, "", "SupplierCode", "SupplierName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select DebitNoteNo,DebitNoteDate,SupplierCode,SupplierName  from Tbl_DebitNoteHt where AccountYear ='" + MdlAuto.StrAccYear + "' and SupplierCode= '" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = " select DebitNoteNo,DebitNoteDate,SupplierCode,SupplierName  from Tbl_DebitNoteHt where AccountYear ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "DebitNoteNo", "DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "SupplierCode", "Party Code", "SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    //else if (MdlAuto.StrReportVar == "DNoteInvoice")
                    //{
                    //    StrSql = "select DebitNoteNo,DebitNoteDate,SupplierCode,SupplierName  from Tbl_DebitNoteHt where AccountYear ='" + MdlAuto.StrAccYear + "'";
                    //    SW.SWComSearch(StrSql, "", "DebitNoteNo", "DebitNoteDate", this, "where", "DebitNote No", "DebitNote Date", "Desc", "SupplierCode", "Party Code", "SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}

                    else if (MdlAuto.StrReportVar == "PurchesBillImport")
                    {
                        StrSql = "SELECT distinct VoucherNo,VoucherDate FROM Tbl_PurBillImporthd where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "CNote")
                    {
                        StrSql = "select CreditNoteNo,CreditNoteDate,CustomerCode,CustomerName  from Tbl_CreditNoteHt where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "CreditNoteNo", "CreditNoteDate", this, "where", "CreditNote No", "CreditNote Date", "Desc", "CustomerCode", "Party Code", "CustomerName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CashReceipt")
                    {
                        StrSql = "SELECT distinct VoucherNo,VoucherDate FROM Tbl_CashReceiptHt where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Bankpayment")
                    {
                        StrSql = "SELECT distinct VoucherNo,VoucherDate FROM Tbl_BankPaymentHt where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "BankReceipt")
                    {
                        StrSql = "SELECT distinct VoucherNo,VoucherDate FROM Tbl_BankReceiptHt where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "ExpenseJournal")
                    {
                        StrSql = "SELECT distinct VoucherNo,VoucherDate FROM Tbl_ExpenseJournalHt where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VoucherNo", "VoucherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "GenJournal")
                    {
                        StrSql = "SELECT distinct VocherNo,VocherDate FROM Tbl_GeneralJournalHd where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "VocherNo", "VocherDate", this, "where", "Voucher No", "Voucher Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    #endregion

                    #region Payroll
                    if (MdlAuto.StrReportVar == "Attendance")
                    {
                        if (CmbRptType.Text == "Punch Report")
                        {
                            StrSql = "SELECT DISTINCT A.EmployeeCode,B.EmployeeName FROM Tbl_TempEmpAttendanceDet A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode";
                            SW.SWComSearch(StrSql, "", " A.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (CmbRptType.Text == "Attendance Register")
                        {
                            StrSql = "SELECT DISTINCT EmployeeCode,EmployeeName FROM ViwEmployeeAttendanceDet";
                            SW.SWComSearch(StrSql, "", " EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (CmbRptType.Text == "Employee Attendance")
                        {
                            StrSql = "SELECT DISTINCT A.EmployeeCode,B.EmployeeName FROM ViwEmployeeAttendanceDateDet A,Tbl_EmployeeMaster B where A.EmployeeCode=B.EmployeeCode";
                            SW.SWComSearch(StrSql, "", " A.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }
                    else if (MdlAuto.StrReportVar == "EmpCTC")
                    {
                        StrSql = "SELECT DISTINCT EmployeeCode,EmployeeName FROM Tbl_EmployeeMaster where EmployeeCode=EmployeeCode";
                        SW.SWComSearch(StrSql, "", " EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "BonusDet")
                    {
                        StrSql = "SELECT distinct TransactionNo,TransactionDate FROM Tbl_BonusHd A where AccountYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "TransactionNo", "TransactionDate", this, "where", "Transaction No", "Transaction Date", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    //else if (MdlAuto.StrReportVar == "OTWagesReport")
                    //{
                    //    StrSql = "select distinct a.EmployeeCode,b.EmployeeName from vw_OT_Wages_Report a inner join tbl_employeemaster b on a.employeecode=b.employeecode where a.AccYear ='" + MdlAuto.StrAccYear + "'";
                    //    SW.SWComSearch(StrSql, "", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}
                    #endregion

                    #region Form Reports

                    else if (MdlAuto.StrReportVar == "Form10C")
                    {
                        StrSql = "SELECT DISTINCT EmployeeCode,EmployeeName FROM Tbl_EmployeeMaster where EmployeeCode=EmployeeCode";
                        SW.SWComSearch(StrSql, "", " EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Form13")
                    {
                        StrSql = "SELECT DISTINCT EmployeeCode,EmployeeName FROM Tbl_EmployeeMaster where EmployeeCode=EmployeeCode";
                        SW.SWComSearch(StrSql, "", " EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "Form19")
                    {
                        StrSql = "SELECT DISTINCT EmployeeCode,EmployeeName FROM Tbl_EmployeeMaster where EmployeeCode=EmployeeCode";
                        SW.SWComSearch(StrSql, "", " EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    #endregion

                    #region Stores

                    else if (MdlAuto.StrReportVar == "SupplierGRN")
                    {
                        StrSql = "SELECT distinct GrnNo,GrnDate,SupplierCode,SupplierName FROM Tbl_SupGrnHd A where AccYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "GrnNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "SupplierCode", "Supplier Code", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "PartStock")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_PartStock a,Tbl_Location b where a.LocationCode=b.LocationCode";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_PartStock a,Tbl_Location b where a.LocationCode=b.LocationCode";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.ItemCode,b.ItemName  from Tbl_PartStock a, ViwItemDetails b  where a.ItemCode=b.ItemCode  and  a.LocationCode= '" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.ItemCode,b.ItemName  from Tbl_PartStock a, Tbl_ItemHd b  where a.ItemCode=b.ItemCode";
                            }
                            SW.SWComSearch(StrSql, "", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "SubGrn")
                    {
                        StrSql = "SELECT distinct SCGrnNo,SCGrnDate,SubContName FROM Tbl_SCGrnHd where AccYear ='" + MdlAuto.StrAccYear + "'  and  SCGrnType='" + CmbAccountYear.Text + "'";
                        SW.SWComSearch(StrSql, "", "SCGrnNo", "SCGrnDate", this, "where", "SubGrn No", "SubGrn Date", "Desc", "SubContName", "SubContractor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "SuppGRNSummary")
                    {
                        StrSql = "SELECT distinct SupplierCode,SupplierName FROM Tbl_SupGrnHd A where AccYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "SupplierCode", "SupplierName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }


                    else if (MdlAuto.StrReportVar == "InwardStock")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct ToLocationCode,b.LocationName from Tbl_StockInwardNoteHd a,Tbl_Location b where a.LocationCode=b.LocationCode";
                            }
                            else
                            {
                                StrSql = "select distinct ToLocationCode,b.LocationName from Tbl_StockInwardNoteHd a,Tbl_Location b where a.LocationCode=b.LocationCode";
                            }
                            SW.SWComSearch(StrSql, "", "ToLocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.ItemCode,b.ItemName  from Tbl_StockInwardNoteDt a, Tbl_ItemHd b,Tbl_StockInwardNoteHd c where a.ItemCode=b.ItemCode and a.StockInwardNo =c.StockInwardNo and c.ToLocationCode= '" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.ItemCode,b.ItemName  from Tbl_StockInwardNoteDt a, Tbl_ItemHd b,Tbl_StockInwardNoteHd c where a.ItemCode=b.ItemCode and a.StockInwardNo =c.StockInwardNo";
                            }
                            SW.SWComSearch(StrSql, "", "a.ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "StockTransferInwardNote")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_STInwardHd a,Tbl_Location b where a.LocationCode=b.LocationCode";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_STInwardHd a,Tbl_Location b where a.LocationCode=b.LocationCode";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.RetItemCode,b.ItemName  from Tbl_STInwardDt a, ViwItemAllDetails b,Tbl_STInwardHd c where a.RetItemCode=b.ItemCode and a.STInwardNo =c.STInwardNo and c.LocationCode= '" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.RetItemCode,b.ItemName  from Tbl_STInwardDt a, ViwItemAllDetails b,Tbl_STInwardHd c where a.RetItemCode=b.ItemCode and a.STInwardNo =c.STInwardNo";
                            }
                            SW.SWComSearch(StrSql, "", "a.RetItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "SCDC")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_SCDcHd a,Tbl_Location b where a.LocationCode=b.LocationCode and  a.DCType='" + CmbAccountYear.Text + "' and DesMemoNo= '" + txtBased.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_SCDcHd a,Tbl_Location b where a.LocationCode=b.LocationCode and  a.DCType='" + CmbAccountYear.Text + "' and   AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (MdlAuto.UNAPPROVEDVENDOR == "1")
                            {
                                if (txtOption.Text != "")
                                {
                                    StrSql = "select distinct DesMemoNo,DesMemoDate  from Tbl_SCDcHd  where  DCType='" + CmbAccountYear.Text + "' and LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                                }
                                else
                                {
                                    StrSql = "select distinct DesMemoNo,DesMemoDate from Tbl_SCDcHd where  DCType='" + CmbAccountYear.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                                }
                                SW.SWComSearch(StrSql, "", "DesMemoNo", "DesMemoDate", this, "where", "Dc No", "Dc Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                if (txtOption.Text != "")
                                {
                                    StrSql = "select distinct DesMemoNo,DesMemoDate,SubContName  from Tbl_SCDcHd  where  DCType='" + CmbAccountYear.Text + "' and LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                                }
                                else
                                {
                                    StrSql = "select distinct DesMemoNo,DesMemoDate,SubContName  from Tbl_SCDcHd where  DCType='" + CmbAccountYear.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                                }
                                SW.SWComSearch(StrSql, "", "DesMemoNo", "DesMemoDate", this, "where", "Dc No", "Dc Date", "", "SubContName", "Subcontractor Name", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }
                    else if (MdlAuto.StrReportVar == "STOutward")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_STOutwardHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.OutwardNo= '" + txtBased.Text + "' and a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_STOutwardHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct OutwardNo,OutwardDate from Tbl_STOutwardHd where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct OutwardNo,OutwardDate from Tbl_STOutwardHd where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "OutwardNo", "OutwardDate", this, "where", "Outward No", "Outward Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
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
                                StrSql = "select distinct a.ScCode,b.PartyName  from Tbl_ScStock a, Tbl_VendorHd  b where a.ScCode =b.PartyCode and a.Qty>0 and  a.LocationCode ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.ScCode,b.PartyName  from Tbl_ScStock a,Tbl_VendorHd b where  a.ScCode =b.PartyCode and Qty>0";
                            }
                            SW.SWComSearch(StrSql, "", "a.SCCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "FlashReportNew")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct FlashNo,FlashDt from Tbl_FlashSuppRptHd where  1=1 and   TypeN='" + CmbAccountYear.Text + "' and   Accyr='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct FlashNo,FlashDt from Tbl_FlashSuppRptHd where  1=1 and   TypeN='" + CmbAccountYear.Text + "' and   Accyr='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "FlashNo", "FlashDt", this, "where", "Flash No", "Flash Dt", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                             
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (MdlAuto.UNAPPROVEDVENDOR == "1")
                            {
                                if (txtOption.Text != "")
                                {
                                    StrSql = " select distinct SupCode,SupName from  Tbl_FlashSuppRptHd where TypeN='" + CmbAccountYear.Text + "' and   Accyr='" + MdlAuto.StrAccYear + "'";
                                }
                                else
                                {
                                    StrSql = "select distinct SupCode,SupName from  Tbl_FlashSuppRptHd where  TypeN='" + CmbAccountYear.Text + "' and   Accyr='" + MdlAuto.StrAccYear + "'";
                                }
                                SW.SWComSearch(StrSql, "", "SupCode", "SupName", this, "where", "Sup Code", "Sup Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }
                    //else
                    //{
                    //    if (txtOption.Text != "")
                    //    {
                    //        StrSql = "select distinct DesMemoNo,DesMemoDate,SubContName  from Tbl_SCDcHd  where  DCType='" + CmbAccountYear.Text + "' and LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                    //    }
                    //    else
                    //    {
                    //        StrSql = "select distinct DesMemoNo,DesMemoDate,SubContName  from Tbl_SCDcHd where  DCType='" + CmbAccountYear.Text + "' and AccYear='" + MdlAuto.StrAccYear + "'";
                    //    }
                    //    SW.SWComSearch(StrSql, "", "DesMemoNo", "DesMemoDate", this, "where", "Dc No", "Dc Date", "", "SubContName", "Subcontractor Name", "", "", "", "", "", "", "", "", "", 0, "");
                    //    return;
                    //}





                    else if (MdlAuto.StrReportVar == "SCPORpt")
                    {
                         String Approvepo = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");

                         if (Approvepo == "Yes")
                         {

                             if (Convert.ToInt32(strOptBase) == 0)
                             {
                                 if (txtBased.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.SCCode ='" + txtBased.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.PONo ='" + txtBased.Text + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.SCCode ='" + txtBased.Text + "' and  a.PONo ='" + TxtBase2.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.Status='Approved' and a.LocationCode=b.LocationCode and A.Accyr ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 1)
                             {
                                 if (txtOption.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "SELECT distinct a.SCCode,b.PartyName FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where a.Status='Approved' and A.Accyr ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "SELECT distinct a.SCCode,b.PartyName FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where a.Status='Approved' and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "SELECT distinct a.SCCode,b.PartyName FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where a.Status='Approved' and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' and a.PONo='" + TxtBase2.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "SELECT distinct a.SCCode,b.PartyName FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where a.Status='Approved' and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.PONo='" + TxtBase2.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.SCCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 2)
                             {
                                 if (txtOption.Text == "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct a.PONo,a.PODt FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where a.Status='Approved' and A.Accyr ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct a.PONo,a.PODt FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where a.Status='Approved' and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct a.PONo,a.PODt FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where a.Status='Approved' and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and a.SCCode='" + txtBased.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct a.PONo,a.PODt FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where a.Status='Approved' and A.Accyr ='" + MdlAuto.StrAccYear + "'  and a.SCCode='" + txtBased.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.PONo", "a.PODt", this, "where", "Po No", "Po Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                         }
                         else
                         {

                             if (Convert.ToInt32(strOptBase) == 0)
                             {
                                 if (txtBased.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.LocationCode=b.LocationCode and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.SCCode ='" + txtBased.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.LocationCode=b.LocationCode and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.PONo ='" + txtBased.Text + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.LocationCode=b.LocationCode and A.Accyr ='" + MdlAuto.StrAccYear + "' and a.SCCode ='" + txtBased.Text + "' and  a.PONo ='" + TxtBase2.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_ScPoHd a,Tbl_Location b where a.LocationCode=b.LocationCode and A.Accyr ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 1)
                             {
                                 if (txtOption.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "SELECT distinct a.SCCode,b.PartyName FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where A.Accyr ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "SELECT distinct a.SCCode,b.PartyName FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where A.Accyr ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "SELECT distinct a.SCCode,b.PartyName FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where A.Accyr ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' and a.PONo='" + TxtBase2.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "SELECT distinct a.SCCode,b.PartyName FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where A.Accyr ='" + MdlAuto.StrAccYear + "' and a.PONo='" + TxtBase2.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.SCCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 2)
                             {
                                 if (txtOption.Text == "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct a.PONo,a.PODt FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where A.Accyr ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct a.PONo,a.PODt FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where A.Accyr ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct a.PONo,a.PODt FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where A.Accyr ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and a.SCCode='" + txtBased.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct a.PONo,a.PODt FROM Tbl_ScPoHd A left join Tbl_VendorHd B on A.SCCode=B.PartyCode where A.Accyr ='" + MdlAuto.StrAccYear + "'  and a.SCCode='" + txtBased.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.PONo", "a.PODt", this, "where", "Po No", "Po Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }

                         }





                        //if (Convert.ToInt32(strOptBase) == 0)
                        //{
                        //    if (txtBased.Text != "")
                        //    {
                        //        StrSql = "select  distinct  a.LocationCode,b.LocationName from Tbl_ScPOHd a,Tbl_Location b where a.LocationCode=b.LocationCode  and PONO= '" + txtBased.Text + "' and AccYr='" + MdlAuto.StrAccYear + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select  distinct a.LocationCode,b.LocationName from Tbl_ScPOHd a,Tbl_Location b where a.LocationCode=b.LocationCode and   AccYr='" + MdlAuto.StrAccYear + "'";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                        //else if (Convert.ToInt32(strOptBase) == 1)
                        //{
                        //    if (txtOption.Text != "")
                        //    {
                        //        StrSql = "select distinct a.PoNo,a.PoDt,b.PartyName  from Tbl_ScPOHd a,Tbl_VendorHd  b where a.ScCode=b.PartyCode and  b.PartyType in('SubContractor','Both') and  a.LocationCode= '" + txtOption.Text + "' and a.AccYr='" + MdlAuto.StrAccYear + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct a.PoNo,a.PoDt,b.PartyName  from Tbl_ScPOHd a,Tbl_VendorHd  b where a.ScCode=b.PartyCode  and  b.PartyType in('SubContractor','Both')  and  a.AccYr='" + MdlAuto.StrAccYear + "'";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "a.PoNo", "a.PODt", this, "where", "PO No", "PO Date", "", "b.PartyName", "SubContractor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                    }
                        else if (MdlAuto.StrReportVar == "JobcardOperation")
                    {
                        //if (Convert.ToInt32(strOptBase) == 0)
                        //{
                        //    if (txtBased.Text != "")
                        //    {
                        //        StrSql = "select distinct JobCardNo from viwjobarddrawing where ItemName='" + txtBased.Text + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct JobCardNo from viwjobarddrawing";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "JobCardNo", "", this, "where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                        //else if (Convert.ToInt32(strOptBase) == 1)
                        //{
                        //    if (txtOption.Text != "")
                        //    {
                        //        StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing where JobCardNo= '" + txtOption.Text + "' ";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}

                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct JobCardNo from viwjobarddrawing";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct JobCardNo from viwjobarddrawing where ItemCode='" + txtBased.Text + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct JobCardNo from viwjobarddrawing  where ItemCode='" + txtBased.Text + "'and OpCode='" + TxtBase2.Text + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct JobCardNo from viwjobarddrawing WHERE OpCode='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "JobCardNo", "", this, "where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing WHERE JobCardNo='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing WHERE JobCardNo='" + txtOption.Text + "'and OpCode='" + TxtBase2.Text + "' ";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing WHERE OpCode='" + TxtBase2.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct OpCode,OperationName from viwjobarddrawing";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "SELECT distinct OpCode,OperationName from viwjobarddrawing WHERE JobCardNo='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "SELECT distinct OpCode,OperationName from viwjobarddrawing where JobCardNo='" + txtOption.Text + "'  and ItemCode='" + txtBased.Text + "' ";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "SELECT distinct  OpCode,OperationName from viwjobarddrawing where ItemCode='" + txtBased.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "OpCode", "OperationName", this, "where", "Operation No", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                    }

                    else if (MdlAuto.StrReportVar == "PurIndentRpt")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_PurIndentHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.Indent_No='" + txtBased.Text + "' and a.Accyr='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_PurIndentHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.Accyr='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.Indent_No,a.Indent_Dt from Tbl_PurIndentHd a where a.LocationCode='" + txtOption.Text + "' and a.Accyr='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.Indent_No,a.Indent_Dt from Tbl_PurIndentHd a where a.Accyr='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.Indent_No", "a.Indent_Dt", this, "where", "Indent No", "Indent Date", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "InvWareHouse")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.LocationCode not in('FACT-C001','CORP-C001') and a.AccYear='" + MdlAuto.StrAccYear + "' and InvoiceNo ='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from InvoiceDetails a,Tbl_Location b where a.LocationCode=b.LocationCode and a.LocationCode  not in('FACT-C001','CORP-C001') and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = " select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode= '" + txtOption.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' ";
                                //  StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_InvoiceHd b where a.CustomerCode=b.LocationCode and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            else
                            {
                                //StrSql = "select distinct b.InvoiceNo,b.InvoiceDate,CustomerName  from ViwAllVendors a,Tbl_invoiceHd b  where a.CustomerCode=b.LocationCode  and b.LocationCode= '" + txtOption.Text + "' and b.AccYear='" + MdlAuto.StrAccYear + "' ";
                                StrSql = "select distinct InvoiceNo,InvoiceDate,CustomerCode,CustomerName,InvoiceType  from InvoiceDetails where LocationCode not in('FACT-C001','CORP-C001') and AccYear='" + MdlAuto.StrAccYear + "' ";

                            }
                            SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "InvoiceType", "Invoice Type", "", "", "", "", "", 0, "");
                            return;
                        }
                    }


                    else if (MdlAuto.StrReportVar == "RetDC")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_RetDcHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.DcNo='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_RetDcHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct DcNo,DcDate,SupplierName from Tbl_RetDcHd where LocationCode= '" + txtOption.Text + "' and AccYear= '" + MdlAuto.StrAccYear + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct DcNo,DcDate,SupplierName from Tbl_RetDcHd where AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "DcNo", "DcDate", this, "where", "DC No", "DC Date", "Desc", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "RetGRN")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_RetGrnHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.GrnNo='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_RetGrnHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct GrnNo,GrnDate,SupplierName from Tbl_RetGrnHd where LocationCode= '" + txtOption.Text + "' and AccYear= '" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct GrnNo,GrnDate,SupplierName from Tbl_RetGrnHd where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "GrnNo", "GrnDate", this, "where", "GRN No", "GRN Date", "Desc", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "ProdReq")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_productionReqHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.Accyear='" + MdlAuto.StrAccYear + "' and a.ProdRequestNo='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_productionReqHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.Accyear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.ProdRequestNo,a.ProdRequestDate,a.SubContCode,b.PartyName from Tbl_productionReqHd a,Tbl_VendorHd b where a.SubContCode=b.PartyCode and a.LocationCode= '" + txtOption.Text + "' and Accyear= '" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.ProdRequestNo,a.ProdRequestDate,a.SubContCode,b.PartyName from Tbl_productionReqHd a,Tbl_VendorHd b where a.SubContCode=b.PartyCode and Accyear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ProdRequestNo", "a.ProdRequestDate", this, "where", "Production Request No", "Production Request Date", "Desc", "a.SubContCode", "Subcontractor Code", "b.PartyName", "Subcontractor Name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "ProdGRN")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ProductionGrnHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.ProdRequestNo='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_ProductionGrnHd a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct ProductionGrnNo,ProductionGrnDate from Tbl_ProductionGrnHd where LocationCode= '" + txtOption.Text + "' and AccYear= '" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct ProductionGrnNo,ProductionGrnDate from Tbl_ProductionGrnHd where AccYear='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ProductionGrnNo", "ProductionGrnDate", this, "where", "Production No", "Production Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    #endregion

                    #region R&D

                    else if (MdlAuto.StrReportVar == "PurIndent")
                    {
                        StrSql = "SELECT DISTINCT Indent_No,Indent_Dt FROM Tbl_PurIndentHd where Accyr ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "Indent_No", "Indent_Dt", this, "where", "Indent No", "Indent Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    #endregion

                    #region Quality


                    else if (MdlAuto.StrReportVar == "ItemSpec")
                    {
                        StrSql = "SELECT DISTINCT a.ItemCode,b.ItemName,a.UOM FROM Tbl_ItemSpecification a,Tbl_ItemHd b where a.ItemCode=b.ItemCode";
                        SW.SWComSearch(StrSql, "", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }

                    else if (MdlAuto.StrReportVar == "InprocessReport")
                    {
                        StrSql = "SELECT distinct InspectionNo,InspectDate FROM Tbl_InpInspHd where 1=1";
                        SW.SWComSearch(StrSql, "", "InspectionNo", "InspectDate", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else if (MdlAuto.StrReportVar == "CaliEntry")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_CaliEntry a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.EntryNo='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_CaliEntry a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct EntryNo,EntDate from Tbl_CaliEntry where LocationCode= '" + txtOption.Text + "' and AccYear= '" + MdlAuto.StrAccYear + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct EntryNo,EntDate from Tbl_CaliEntry where AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "EntryNo", "EntDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }

                    else if (MdlAuto.StrReportVar == "Inspection")
                    {

                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if ((txtBased.Text != "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct InspNo,InspDt,GRNNo from TBL_SUPPINSPHD  where  SuppCode ='" + txtBased.Text + "' and ItemCode ='" + TxtBase2.Text + "' and  Accyear ='" + MdlAuto.StrAccYear + "' ";
                            }
                            else if ((txtBased.Text != "") && (TxtBase2.Text == ""))
                            {
                                StrSql = "select distinct InspNo,InspDt,GRNNo from TBL_SUPPINSPHD  where  SuppCode ='" + txtBased.Text + "' and Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if ((txtBased.Text == "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct InspNo,InspDt,GRNNo from TBL_SUPPINSPHD  where  ItemCode ='" + TxtBase2.Text + "' and Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct InspNo,InspDt,GRNNo from TBL_SUPPINSPHD where 1=1 and Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "GRNNo", "GRN No", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select Distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where b.PartyType='Supplier' and a.SuppCode=b.PartyCode and  a.InspNo ='" + txtOption.Text + "' and a.ItemCode ='" + TxtBase2.Text + "' and a.Accyear ='" + MdlAuto.StrAccYear + "' ";
                            }
                            else if ((txtOption.Text != "") && (TxtBase2.Text == ""))
                            {
                                StrSql = "select Distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where b.PartyType='Supplier' and a.SuppCode=b.PartyCode and  a.InspNo ='" + txtOption.Text + "' and a.Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if ((txtOption.Text == "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select Distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where b.PartyType='Supplier' and a.SuppCode=b.PartyCode and  a.ItemCode ='" + TxtBase2.Text + "' and a.Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select Distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where b.PartyType='Supplier' and a.SuppCode=b.PartyCode and a.Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.SuppCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if ((txtOption.Text != "") && (txtBased.Text != ""))
                            {
                                StrSql = "select a.ItemCode,b.ItemName from TBL_SUPPINSPHD a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  a.InspNo ='" + txtOption.Text + "' and a.SuppCode ='" + txtBased.Text + "'and a.Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if ((txtOption.Text != "") && (txtBased.Text == ""))
                            {
                                StrSql = "select a.ItemCode,b.ItemName from TBL_SUPPINSPHD a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  a.InspNo ='" + txtOption.Text + "' and a.Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if ((txtOption.Text == "") && (txtBased.Text != ""))
                            {
                                StrSql = "select a.ItemCode,b.ItemName from TBL_SUPPINSPHD a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and  a.SuppCode ='" + txtBased.Text + "' and a.Accyear ='" + MdlAuto.StrAccYear + "' ";
                            }
                            else
                            {
                                StrSql = "select a.ItemCode,b.ItemName from TBL_SUPPINSPHD a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }

                    else if (MdlAuto.StrReportVar == "SCInspection")
                    {

                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if ((txtBased.Text != "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select InspNo,InspDt,GRNNo from Tbl_SCInspHD where  SCName ='" + txtBased.Text + "' and ProdName ='" + TxtBase2.Text + "' and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if ((txtBased.Text != "") && (TxtBase2.Text == ""))
                            {
                                StrSql = "select InspNo,InspDt,GRNNo from Tbl_SCInspHD  where  SCName ='" + txtBased.Text + "' and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if ((txtBased.Text == "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select InspNo,InspDt,GRNNo from Tbl_SCInspHD  where  ProdName ='" + TxtBase2.Text + "' and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select InspNo,InspDt,GRNNo from Tbl_SCInspHD where 1=1 and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "GRNNo", "GRN No", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct SCName,SCCode from Tbl_SCInspHD where InspNo ='" + txtOption.Text + "' and ProdName ='" + TxtBase2.Text + "' and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if ((txtOption.Text != "") && (TxtBase2.Text == ""))
                            {
                                StrSql = "select distinct SCName,SCCode from Tbl_SCInspHD where  InspNo ='" + txtOption.Text + "' and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if ((txtOption.Text == "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct SCName,SCCode from Tbl_SCInspHD where  ProdName ='" + TxtBase2.Text + "' and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct SCName,SCCode from Tbl_SCInspHD where 1=1 and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "SCName", "SCCode", this, "where", "Subcontractor Name", "Subcontractor Code", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if ((txtOption.Text != "") && (txtBased.Text != ""))
                            {
                                StrSql = "select distinct ProdName,ProdCode from Tbl_SCInspHD  where InspNo ='" + txtOption.Text + "' and SCName ='" + txtBased.Text + "' and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if ((txtOption.Text != "") && (txtBased.Text == ""))
                            {
                                StrSql = "select distinct ProdName,ProdCode from Tbl_SCInspHD where InspNo ='" + txtOption.Text + "' and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            else if ((txtOption.Text == "") && (txtBased.Text != ""))
                            {
                                StrSql = "select distinct ProdName,ProdCode from Tbl_SCInspHD where  SCName ='" + txtBased.Text + "' and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct ProdName,ProdCode from Tbl_SCInspHD where 1=1 and Accyr ='" + MdlAuto.StrAccYear + "'";
                            }
                            SW.SWComSearch(StrSql, "", "ProdName", "ProdCode", this, "where", "Item Name", "Item Code", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }

                    else if (MdlAuto.StrReportVar == "FinalInspection")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select InspNo,InspDt from Tbl_FinalInspHd where PartNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select InspNo,InspDt from Tbl_FinalInspHd where 1=1 ";
                            }
                            SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct a.PartNo,a.PartName,b.CustomerPartNo from Tbl_FinalInspHd a,viwitemalldetails b  where a.PartNo=b.ItemCode and a.InspNo ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.PartNo,a.PartName,b.CustomerPartNo from Tbl_FinalInspHd a,viwitemalldetails b  where a.PartNo=b.ItemCode";
                            }
                            SW.SWComSearch(StrSql, "", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "FinalInspection(MB)")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select InspNo,InspDt from Tbl_FinalInspHd where PartNo ='" + txtBased.Text + "'";
                            }
                            else
                            {
                                StrSql = "select InspNo,InspDt from Tbl_FinalInspHd where 1=1 ";
                            }
                            SW.SWComSearch(StrSql, "", "InspNo", "InspDt", this, "where", "Inspection No", "Inspection Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct PartNo,PartName from Tbl_FinalInspHd where InspNo ='" + txtOption.Text + "'";
                            }
                            else
                            {
                                StrSql = "select distinct PartNo,PartName from Tbl_FinalInspHd where 1=1 ";
                            }
                            SW.SWComSearch(StrSql, "", "PartNo", "PartName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    else if (MdlAuto.StrReportVar == "PredisInspection")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select InvoiceNo,InvoiceDate from Tbl_PredisInspHd where PartCode ='" + txtBased.Text + "' and Accyear ='" + MdlAuto.StrAccYear + "' ";
                            }
                            else
                            {
                                StrSql = "select InvoiceNo,InvoiceDate from Tbl_PredisInspHd where 1=1 and Accyear ='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "InvoiceNo", "InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != ""))
                            {
                                StrSql = "select distinct a.PartCode,b.ItemName from Tbl_PredisInspHd a, Tbl_ItemHd b where InvoiceNo ='" + txtOption.Text + "' and a.PartCode = b.ItemCode and Accyear ='" + MdlAuto.StrAccYear + "'";
                            }
                            else
                            {
                                StrSql = "select distinct a.PartCode,b.ItemName from Tbl_PredisInspHd a, Tbl_ItemHd b where  a.PartCode = b.ItemCode and Accyear ='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "PartCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                    #endregion
                    else if (MdlAuto.StrReportVar == "MatReq")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_MatReqHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.ReqNo='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_MatReqHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.ReqNo,reqdt,ItemName from dbo.Tbl_MatReqHd a, Tbl_MatReqdt b, Tbl_Itemhd c where a.reqno=b.reqno and b.itemcode=c.itemcode and LocationCode= '" + txtOption.Text + "'  and AccYear= '" + MdlAuto.StrAccYear + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.ReqNo,reqdt,ItemName from dbo.Tbl_MatReqHd a, Tbl_MatReqdt b, Tbl_Itemhd c where a.reqno=b.reqno and b.itemcode=c.itemcode and AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.ReqNo", "reqdt", this, "where", "Request No", "Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }
                    else if (MdlAuto.StrReportVar == "JobcardOperation")
                    {
                        //if (Convert.ToInt32(strOptBase) == 0)
                        //{
                        //    if (txtBased.Text != "")
                        //    {
                        //        StrSql = "select distinct JobCardNo from viwjobarddrawing where ItemName='" + txtBased.Text + "'";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct JobCardNo from viwjobarddrawing";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "JobCardNo", "", this, "where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}
                        //else if (Convert.ToInt32(strOptBase) == 1)
                        //{
                        //    if (txtOption.Text != "")
                        //    {
                        //        StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing where JobCardNo= '" + txtOption.Text + "' ";
                        //    }
                        //    else
                        //    {
                        //        StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing";
                        //    }
                        //    SW.SWComSearch(StrSql, "", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //    return;
                        //}

                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct JobCardNo from viwjobarddrawing";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct JobCardNo from viwjobarddrawing where ItemCode='" + txtBased.Text + "'";
                            }
                            else if (txtBased.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct JobCardNo from viwjobarddrawing  where ItemCode='" + txtBased.Text + "'and OpCode='" + TxtBase2.Text + "'";
                            }
                            else if (txtBased.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct JobCardNo from viwjobarddrawing WHERE OpCode='" + TxtBase2.Text + "'";
                            }
                            SW.SWComSearch(StrSql, "", "JobCardNo", "", this, "where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text == "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text == "")
                            {
                                StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing WHERE JobCardNo='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing WHERE JobCardNo='" + txtOption.Text + "'and OpCode='" + TxtBase2.Text + "' ";
                            }
                            else if (txtOption.Text == "" && TxtBase2.Text != "")
                            {
                                StrSql = "select distinct ItemCode,ItemName from viwjobarddrawing WHERE OpCode='" + TxtBase2.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if (txtOption.Text == "" && txtBased.Text == "")
                            {
                                StrSql = "select distinct OpCode,OperationName from viwjobarddrawing";
                            }
                            else if (txtOption.Text != "" && txtBased.Text == "")
                            {
                                StrSql = "SELECT distinct OpCode,OperationName from viwjobarddrawing WHERE JobCardNo='" + txtOption.Text + "' ";
                            }
                            else if (txtOption.Text != "" && txtBased.Text != "")
                            {
                                StrSql = "SELECT distinct OpCode,OperationName from viwjobarddrawing where JobCardNo='" + txtOption.Text + "'  and ItemCode='" + txtBased.Text + "' ";
                            }
                            else if (txtOption.Text == "" && txtBased.Text != "")
                            {
                                StrSql = "SELECT distinct  OpCode,OperationName from viwjobarddrawing where ItemCode='" + txtBased.Text + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "OpCode", "OperationName", this, "where", "Operation No", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                    }
                    else if (MdlAuto.StrReportVar == "SCPOAMdRpt")
                    {

                         String Approvepo = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");

                         if (Approvepo == "Yes")
                         {

                             if (Convert.ToInt32(strOptBase) == 0)
                             {
                                 if (txtBased.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where  a.Status='Approved' and a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and c.SCCode ='" + txtBased.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where  a.Status='Approved' and a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and a.SubConPoAmdNo ='" + TxtBase2.Text + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where  a.Status='Approved' and a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and c.SCCode ='" + txtBased.Text + "' and  a.SubConPoAmdNo ='" + TxtBase2.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where  a.Status='Approved' and a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 1)
                             {
                                 if (txtOption.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where  a.Status='Approved' and A.AccYear ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where a.Status='Approved' and A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where  a.Status='Approved' and A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where  a.Status='Approved' and A.AccYear ='" + MdlAuto.StrAccYear + "' and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "b.SCCode", "b.SCName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 2)
                             {
                                 if (txtOption.Text == "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and b.SCCode='" + txtBased.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'  and b.SCCode='" + txtBased.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "b.PONo", "b.PODt", this, "where", "SubContractorPo No", "SubContractorPo Date", "Desc", "a.SubConPoAmdNo", "SubContractorPoAmd No", "a.SubConPoAmdDate", "SubContractorPoAmd Date", "", "", "", "", "", "", "", 0, "");
                             }
                         }
                         else
                         {
                             if (Convert.ToInt32(strOptBase) == 0)
                             {
                                 if (txtBased.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and c.SCCode ='" + txtBased.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and a.SubConPoAmdNo ='" + TxtBase2.Text + "'";
                                 }
                                 else if (txtBased.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and c.SCCode ='" + txtBased.Text + "' and  a.SubConPoAmdNo ='" + TxtBase2.Text + "'";
                                 }
                                 else if (txtBased.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "select distinct a.LocationCode,B.LocationName from Tbl_SubConPoAmdHD a,Tbl_Location b,Tbl_SCPOHd c where a.LocationCode=b.LocationCode and A.AccYear ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 SW.SWComSearch(StrSql, "", "a.LocationCode", "B.LocationName", this, "where", "Location code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 1)
                             {
                                 if (txtOption.Text == "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text == "")
                                 {
                                     StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && TxtBase2.Text != "")
                                 {
                                     StrSql = "SELECT distinct b.SCCode,b.SCName FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.SubConPoAmdNo='" + TxtBase2.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "b.SCCode", "b.SCName", this, "where", "SubContractor Code", "SubContractor Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                             }
                             else if (Convert.ToInt32(strOptBase) == 2)
                             {
                                 if (txtOption.Text == "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text == "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "' ";
                                 }
                                 else if (txtOption.Text != "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "' and a.LocationCode='" + txtOption.Text + "'  and b.SCCode='" + txtBased.Text + "' ";
                                 }
                                 else if (txtOption.Text == "" && txtBased.Text != "")
                                 {
                                     StrSql = "SELECT distinct b.PONo,b.PODt,a.SubConPoAmdNo,a.SubConPoAmdDate FROM Tbl_SubConPoAmdHD A left join Tbl_SCPOHd B on A.PONO=B.PONo where A.AccYear ='" + MdlAuto.StrAccYear + "'  and b.SCCode='" + txtBased.Text + "' ";
                                 }
                                 SW.SWComSearch(StrSql, "", "b.PONo", "b.PODt", this, "where", "SubContractorPo No", "SubContractorPo Date", "Desc", "a.SubConPoAmdNo", "SubContractorPoAmd No", "a.SubConPoAmdDate", "SubContractorPoAmd Date", "", "", "", "", "", "", "", 0, "");
                             }


                         }

                    }
                    else if (MdlAuto.StrReportVar == "ReturnToStore")
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if (txtBased.Text != "")
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_RetStoreHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.EntryNo='" + txtBased.Text + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.LocationCode,b.LocationName from Tbl_RetStoreHd a,Tbl_Location b where  a.LocationCode=b.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (txtOption.Text != "")
                            {
                                StrSql = "select distinct a.EntryNo,a.EntryDate,b.ProductCode from dbo.Tbl_RetStoreHd a, Tbl_RetStoreDt b where a.EntryNo=b.EntryNo  and a.LocationCode= '" + txtOption.Text + "'  and AccYear= '" + MdlAuto.StrAccYear + "' ";
                            }
                            else
                            {
                                StrSql = "select distinct a.EntryNo,a.EntryDate,b.ProductCode from dbo.Tbl_RetStoreHd a, Tbl_RetStoreDt b where a.EntryNo=b.EntryNo and AccYear='" + MdlAuto.StrAccYear + "' ";
                            }
                            SW.SWComSearch(StrSql, "", "a.EntryNo", "a.EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }

                    }

                    else
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {

                            if (MdlAuto.StrKeyName != "")
                            {
                                StrSql = "select distinct " + MdlAuto.StrKeyFld + "," + MdlAuto.StrKeyName + " from " + MdlAuto.StrTbName + "";
                                SW.SWComSearch(StrSql, "", "" + MdlAuto.StrKeyFld + "", "" + MdlAuto.StrKeyName + "", this, "", MdlAuto.StrKeyFldDescription, MdlAuto.StrKeyNameDescription, "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct " + MdlAuto.StrKeyFld + " from " + MdlAuto.StrTbName + "";
                                SW.SWComSearch(StrSql, "", "" + MdlAuto.StrKeyFld + "", "", this, "", MdlAuto.StrKeyFldDescription, "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }

                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if (MdlAuto.strBaseName != "")
                            {
                                StrSql = "select distinct " + MdlAuto.strBaseFld + "," + MdlAuto.strBaseName + " from " + MdlAuto.StrTbName + "";
                                SW.SWComSearch(StrSql, "", "" + MdlAuto.strBaseFld + "", "" + MdlAuto.strBaseName + "", this, "", MdlAuto.strBaseDescription, MdlAuto.strBaseNamedescription, "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                            else
                            {
                                StrSql = "select distinct " + MdlAuto.strBaseFld + " from " + MdlAuto.StrTbName + "";
                                SW.SWComSearch(StrSql, "", "" + MdlAuto.strBaseFld + "", "", this, "", MdlAuto.strBaseDescription, "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                                return;
                            }
                        }
                    }



                    }/// End Of Call Search
                #endregion

                #region Mobile Details
                else if (MdlAuto.StrReportVar == "MobileDet")
                {
                    if (ChkCumulative.Checked == true)
                    {

                        StrSql = "SELECT distinct a.MobileNo,a.EmployeeName,b.DepartmentName FROM Tbl_MobileDetails a,Tbl_DepartmentMaster b where a.DepartmentCode=b.DepartmentCode and a.AccYear ='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql, "", "a.MobileNo", "a.EmployeeName", this, "where", "Mobile Number", "Employee Name", "Desc", "b.DepartmentName", "Department Name", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                    else
                    {
                        if (Convert.ToInt32(strOptBase) == 0)
                        {
                            if ((txtBased.Text != "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct a.DepartmentCode,b.DepartmentName from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode and  a.MobileNo ='" + txtBased.Text + "' and a.EmployeeCode ='" + TxtBase2.Text + "' ";
                            }
                            else if ((txtBased.Text != "") && (TxtBase2.Text == ""))
                            {
                                StrSql = "select distinct  a.DepartmentCode,b.DepartmentName from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode and  a.MobileNo ='" + txtBased.Text + "'  ";
                            }
                            else if ((txtBased.Text == "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct  a.DepartmentCode,b.DepartmentName from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode and  a.EmployeeCode ='" + TxtBase2.Text + "'  ";
                            }
                            else
                            {
                                StrSql = "select distinct  a.DepartmentCode,b.DepartmentName from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode  ";
                            }
                            SW.SWComSearch(StrSql, "", "a.DepartmentCode", "b.DepartmentName", this, "where", "Department Code", "Department Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 1)
                        {
                            if ((txtOption.Text != "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct a.MobileNo,a.EmployeeName,b.DepartmentName,a.MobileProvider from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode and  a.DepartmentCode ='" + txtOption.Text + "' and a.EmployeeCode ='" + TxtBase2.Text + "' ";
                            }
                            else if ((txtOption.Text != "") && (TxtBase2.Text == ""))
                            {
                                StrSql = "select distinct a.MobileNo,a.EmployeeName,b.DepartmentName,a.MobileProvider from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode and  a.DepartmentCode ='" + txtOption.Text + "'  ";
                            }
                            else if ((txtOption.Text == "") && (TxtBase2.Text != ""))
                            {
                                StrSql = "select distinct a.MobileNo,a.EmployeeName,b.DepartmentName,a.MobileProvider from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode and  a.EmployeeCode ='" + TxtBase2.Text + "'  ";
                            }
                            else
                            {
                                StrSql = "select distinct a.MobileNo,a.EmployeeName,b.DepartmentName,a.MobileProvider from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode  ";
                            }
                            SW.SWComSearch(StrSql, "", "a.MobileNo", "a.EmployeeName", this, "where", "Mobile Number", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        else if (Convert.ToInt32(strOptBase) == 2)
                        {
                            if ((txtOption.Text != "") && (txtBased.Text != ""))
                            {
                                StrSql = "select distinct a.EmployeeCode,a.EmployeeName,b.DepartmentName,a.DepartmentCode from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode and  a.DepartmentCode ='" + txtOption.Text + "' and a.MobileNo ='" + txtBased.Text + "' ";
                            }
                            else if ((txtOption.Text != "") && (txtBased.Text == ""))
                            {
                                StrSql = "select distinct a.EmployeeCode,a.EmployeeName,b.DepartmentName,a.DepartmentCode  from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode and  a.DepartmentCode ='" + txtOption.Text + "'  ";
                            }
                            else if ((txtOption.Text == "") && (txtBased.Text != ""))
                            {
                                StrSql = "select distinct a.EmployeeCode,a.EmployeeName,b.DepartmentName,a.DepartmentCode  from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode and  a.MobileNo ='" + txtBased.Text + "'  ";
                            }
                            else
                            {
                                StrSql = "select distinct a.EmployeeCode,a.EmployeeName,b.DepartmentName,a.DepartmentCode  from Tbl_MobileDetails a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c  where  a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode  ";
                            }
                            SW.SWComSearch(StrSql, "", "a.EmployeeCode", "a.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                    }
                }
                      #region Mobile Details
                else if (MdlAuto.StrReportVar == "GateInwardSupplier")
                {
                    if (CmbAccountYear.Text != "")
                    {
                        if (CmbAccountYear.Text == "GateInwardSupplier")
                        {

                            StrSql = "select distinct InwardNo,InwardDate,vendorcode,vendorname from tbl_gateinward where  vendortype='Supplier'";
                            SW.SWComSearch(StrSql, "", "InwardNo", "InwardDate", this, "where", "Inward No", "Inward Date", "Asc", "vendorcode", "vendor code", "vendorname", "vendor name", "", "", "", "", "", "", "", 0, "");
                            return;
                        }
                        if (CmbAccountYear.Text == "GateInwardCustomer")
                        {

                            StrSql = "select distinct InwardNo,InwardDate,vendorcode,vendorname from tbl_gateinward where  vendortype='Customer'";
                            SW.SWComSearch(StrSql, "", "InwardNo", "InwardDate", this, "where", "Inward No", "Inward Date", "Asc", "vendorcode", "vendor code", "vendorname", "vendor name", "", "", "", "", "", "", "", 0, "");
                        }
                        if (CmbAccountYear.Text == "GateInwardRetGRN")
                        {

                            StrSql = "select distinct InwardNo,InwardDate,vendorcode,vendorname from tbl_gateinward where  vendortype='Retunable GRN'";
                            SW.SWComSearch(StrSql, "", "InwardNo", "InwardDate", this, "where", "Inward No", "Inward Date", "Asc", "vendorcode", "vendor code", "vendorname", "vendor name", "", "", "", "", "", "", "", 0, "");
                        }
                        if (CmbAccountYear.Text == "GateInwardSubContractor")
                        {

                            StrSql = "select distinct InwardNo,InwardDate,vendorcode,vendorname from tbl_gateinward where  vendortype='SubContractor'";
                            SW.SWComSearch(StrSql, "", "InwardNo", "InwardDate", this, "where", "Inward No", "Inward Date", "Asc", "vendorcode", "vendor code", "vendorname", "vendor name", "", "", "", "", "", "", "", 0, "");
                        }
                        if (CmbAccountYear.Text == "GateInwardBoth")
                        {

                            StrSql = "select distinct InwardNo,InwardDate,vendorcode,vendorname from tbl_gateinward where  vendortype='Both'";
                            SW.SWComSearch(StrSql, "", "InwardNo", "InwardDate", this, "where", "Inward No", "Inward Date", "Asc", "vendorcode", "vendor code", "vendorname", "vendor name", "", "", "", "", "", "", "", 0, "");
                        }
                        if (CmbAccountYear.Text == "GateInwardSalesReturn")
                        {

                            StrSql = "select distinct InwardNo,InwardDate,vendorcode,vendorname from tbl_gateinward where  vendortype='Sales Return'";
                            SW.SWComSearch(StrSql, "", "InwardNo", "InwardDate", this, "where", "Inward No", "Inward Date", "Asc", "vendorcode", "vendor code", "vendorname", "vendor name", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                  
                }
                      #endregion

                #endregion


                #region Month & Year Basis
                else if (MdlAuto.StrReportVar == "SalaryTransferBank")
                {
                    if (CmbMonth.Text != "" && TxtYear.Text != "")
                    {
                        StrSql = "select distinct BankName from Tbl_SalaryProcessCheck A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.PMonth='" + CmbMonth.Text + "' and A.PYear='" + TxtYear.Text + "' and BankName<>''";
                        SW.SWComSearch(StrSql, "", "BankName", "", this, "where", "Ban kName", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        return;
                    }
                }
                #endregion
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
                strOptBase = 0;
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    strOptBase = 0;
                    if (MdlAuto.StrReportVar == "SubGrn" || MdlAuto.StrReportVar == "SCDC" || MdlAuto.StrReportVar == "DNote")
                    {
                    if (MdlAuto.CompanyName != "RJ")
                    {

                        if (CmbAccountYear.Text != "")
                        {
                            Callsearch();
                            FrmView FrmV = new FrmView(this, "RepNew");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Please Select the Report Type", SW.strCompanyName);
                            return;
                        }


                    }
                    else
                    {

                        Callsearch();
                        FrmView FrmV = new FrmView(this, "RepNew");
                        FrmV.Show(this);
                    }
                    }
                    else
                    {

                        Callsearch();
                        FrmView FrmV = new FrmView(this, "RepNew");
                        FrmV.Show(this);
                    }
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
                Callsearch();
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RepNew");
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
                        FrmView FrmV = new FrmView(this, "RepNew");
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
                    Callsearch();
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RepNew");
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
               
                if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                {
                    CmbAccountYear.Visible = true;
                }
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

                    LblAccountYear.Visible = false;
                    CmbAccountYear.Visible = false;
                    if (MdlAuto.StrReportVar == "SubGrn" || MdlAuto.StrReportVar == "SCDC" || MdlAuto.StrReportVar == "MaintainenceCheckList" || MdlAuto.StrReportVar == "FlashReportNew")
                    {
                        LblAccountYear.Visible = true;
                        CmbAccountYear.Visible = true;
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
                    lblOptionF1.Visible = false;
                    txtOption.Clear();
                    TxtBase2.Clear();
                    txtBased.Clear();
                   
                }
                if (MdlAuto.StrReportVar == "Inspection")
                {

                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    LblBase2.Text = MdlAuto.strBaseNamedescription;
                    txtOption.Visible = true;
                    txtBased.Visible = true;
                    lblOption.Visible = true;
                    lblBase.Visible = true;
                    TxtBase2.Visible = true;
                    LblBase2.Visible = true;
                    txtdtfrom.Visible = false;
                    txtdtto.Visible = false;
                    LblFrom.Visible = false;
                    LblTo.Visible = false;
                    DTPFrom.Visible = false;
                    DTPTo.Visible = false;
                    return;

                }
                if (MdlAuto.StrReportVar == "CustomerQuotation")
                {
                    ChkCumulative.Visible = true;
                    ChkCumulative.Text = "Included Techincal Document";

                }
                if (MdlAuto.StrReportVar == "SCInspection")
                {

                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    LblBase2.Text = MdlAuto.strBaseNamedescription;
                    txtOption.Visible = true;
                    txtBased.Visible = true;
                    lblOption.Visible = true;
                    lblBase.Visible = true;
                    TxtBase2.Visible = true;
                    LblBase2.Visible = true;
                    txtdtfrom.Visible = false;
                    txtdtto.Visible = false;
                    LblFrom.Visible = false;
                    LblTo.Visible = false;
                    DTPFrom.Visible = false;
                    DTPTo.Visible = false;
                    return;

                }
                if (MdlAuto.StrReportVar == "FinalInspection")
                {
                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    txtOption.Visible = true;
                    txtBased.Visible = true;
                    lblOption.Visible = true;
                    lblBase.Visible = true;
                    txtdtfrom.Visible = false;
                    txtdtto.Visible = false;
                    LblFrom.Visible = false;
                    LblTo.Visible = false;
                    DTPFrom.Visible = false;
                    DTPTo.Visible = false;
                    return;
                }
                if (MdlAuto.StrReportVar == "PredisInspection")
                {
                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    txtOption.Visible = true;
                    txtBased.Visible = true;
                    lblOption.Visible = true;
                    lblBase.Visible = true;
                    txtdtfrom.Visible = false;
                    txtdtto.Visible = false;
                    LblFrom.Visible = false;
                    LblTo.Visible = false;
                    DTPFrom.Visible = false;
                    DTPTo.Visible = false;
                    return;
                }
                if (MdlAuto.StrReportVar == "SCPORpt" || MdlAuto.StrReportVar == "SCPOAMdRpt")
                {
                    TxtBase2.Clear();
                    LblBase2.Text = MdlAuto.strBaseNamedescription;
                    TxtBase2.Visible = true;
                    LblBase2.Visible = true;
                }
                if (MdlAuto.StrReportVar == "JobcardOperation")
                {
                    TxtBase2.Clear();
                    LblBase2.Text = MdlAuto.strBaseNamedescription;
                    TxtBase2.Visible = true;
                    LblBase2.Visible = true;
                }
                if (MdlAuto.StrReportVar == "OutStandingRemainder"|| MdlAuto.StrReportVar == "OutStandingAgeing")
                {
                    OptBetweenDates.Visible = false;
                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    txtOption.Visible = true;
                    txtBased.Visible = false;
                    lblOption.Visible = true;
                    lblBase.Visible = false;
                    txtdtfrom.Visible = true;
                    txtdtto.Visible = false;
                    LblFrom.Visible = true;
                    LblFrom.Text = "Cut off Date";
                    LblTo.Visible = false;
                    DTPFrom.Visible = true;
                    DTPTo.Visible = false;
                    return;
                }

                if (MdlAuto.StrReportVar == "FlashReportNew")
                {
                    OptBetweenDates.Visible = true;
                    lblOption.Text = MdlAuto.StrKeyFldDescription;
                    lblBase.Text = MdlAuto.strBaseDescription;
                    txtOption.Visible = true;
                    lblOption.Visible = true;
                    txtBased.Visible = false;
                    lblBase.Visible = false;
                    txtdtfrom.Visible = false;
                    txtdtto.Visible = false;
                    LblFrom.Visible = false;
                    //LblFrom.Text = "Cut off Date";
                    LblTo.Visible = false;
                    DTPFrom.Visible = false;
                    DTPTo.Visible = false;
                    return;
                }

                if (MdlAuto.StrReportVar == "InvoiceRet")
                {
                    CmbAccountYear.Visible = true;
                    LblAccountYear.Visible = true;
                    CmbAccountYear.SelectedIndex = -1;
                }

                if (MdlAuto.StrReportVar == "SchVsGrn")
                {
                    CmbMonth.Visible = true;
                    CmbMonth.Visible = true;
                    CmbMonth.SelectedIndex = -1;
                    TxtYear.Visible = true;
                }
                if (MdlAuto.StrReportVar == "DNote")
                {
                    CmbAccountYear.Visible = true;
                    LblAccountYear.Visible = true;
                    CmbAccountYear.SelectedIndex = -1;
                    if (MdlAuto.CompanyName == "RJ")
                    {
                        CmbAccountYear.Visible = false;
                        LblAccountYear.Visible = false;
                    }
                }
                if (MdlAuto.StrReportVar == "BreakDownReport" || MdlAuto.StrReportVar == "BreakDownMaintanceRpt")
                {
                    txtBased.Visible = false;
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
                
                    strOptBase = 0;
                    if (MdlAuto.StrReportVar == "SubGrn" || MdlAuto.StrReportVar == "SCDC" || MdlAuto.StrReportVar == "GateInwardSupplier" || MdlAuto.StrReportVar == "MaintainenceCheckList" || MdlAuto.StrReportVar == "DNote")
                    {
                        if (MdlAuto.CompanyName != "RJ")
                        {
                            if (CmbAccountYear.Text != "")
                            {
                                Callsearch();
                                FrmView FrmV = new FrmView(this, "RepNew");
                                FrmV.Show(this);
                            }
                            else
                            {
                                MessageBox.Show("Please Select the Report Type", SW.strCompanyName);
                                return;
                            }
                        }
                        else
                        {
                            Callsearch();
                            FrmView FrmV = new FrmView(this, "RepNew");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        Callsearch();
                        FrmView FrmV = new FrmView(this, "RepNew");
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
                
                    strOptBase = 0;
                    if ((int)e.KeyCode == (int)Keys.F1)
                    {
                        if (MdlAuto.StrReportVar == "SubGrn" || MdlAuto.StrReportVar == "SCDC" || MdlAuto.StrReportVar == "DNote")
                        {
                            if (MdlAuto.CompanyName != "RJ")
                            {
                                if (CmbAccountYear.Text != "")
                                {
                                    Callsearch();
                                    FrmView FrmV = new FrmView(this, "RepNew");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    MessageBox.Show("Please Select the Report Type", SW.strCompanyName);
                                    return;
                                }
                            }
                            else
                            {

                                Callsearch();
                                FrmView FrmV = new FrmView(this, "RepNew");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {

                            Callsearch();
                            FrmView FrmV = new FrmView(this, "RepNew");
                            FrmV.Show(this);
                        }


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

        //private void OptBetweenDates_Leave(object sender, EventArgs e)
        //{
        //    OptBetweenDates.Visible = true;
        //}

        private void OptBetweenDates_Leave(object sender, EventArgs e)
        {
            if (MdlAuto.StrReportVar != "WeeklySplit")
                OptBetweenDates.Visible = true;
        }




        private void OptAll_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
               

                if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                {
                    CmbAccountYear.Visible = true;
                }
                if (MdlAuto.intOptBet == 1)
                {
                    if (MdlAuto.StrReportVar != "WeeklySplit")
                        OptBetweenDates.Visible = true;
                }

                //if (MdlAuto.intOptBet == 1)
                //{
                //    OptBetweenDates.Visible = true;
                //}

              
                    LblAccountYear.Visible = false;
                    CmbAccountYear.Visible = false;

                    if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                    {
                        CmbAccountYear.Visible = true;
                        LblAccountYear.Visible = true;
                    }
                    if (MdlAuto.StrReportVar == "CustomerQuotation")
                    {
                        ChkCumulative.Visible = true;
                        ChkCumulative.Text = "Included Techincal Document";

                    }
                
                
                lblOption.Visible = false;
                txtOption.Visible = false;

                lblBase.Visible = false;
                txtBased.Visible = false;

                LblBase2.Visible = false;
                TxtBase2.Visible = false;
                if (MdlAuto.StrReportVar == "InvoiceRet")
                {
                    CmbAccountYear.Visible = true;
                    LblAccountYear.Visible = true;
                    CmbAccountYear.Visible = true;
                    CmbAccountYear.SelectedIndex = -1;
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
                Callsearch();
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RepNew");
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
                        FrmView FrmV = new FrmView(this, "RepNew");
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
                    Callsearch();
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RepNew");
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

                #region Other Reprots

                if (MdlAuto.StrReportVar == "EmpCTC")
                {
                    DataTable DtEmpCTC = new DataTable();
                    DtEmpCTC = BL.EmployeeCTC("EmployeeBased", txtOption.Text);
                }

                else if (MdlAuto.StrReportVar == "Attendance")
                {
                    if (CmbRptType.Text == "")
                    {
                        MessageBox.Show("Report type should not be empty");
                        return;
                    }


                    DateTime stdate = Convert.ToDateTime(txtdtfrom.Text); 
                    DateTime enddate = Convert.ToDateTime(txtdtto.Text);
                    strFormula = "";
                    if (CmbRptType.Text == "Punch Report")
                    {
                        DataTable dtDelete = new DataTable();
                        dtDelete = BL.SelectPunchReportDet("", "DeleteTempTable", "", "");
                        //string qrydel = "Delete from Tbl_TempEmpAttendanceDet";
                        string strFormula1 = "";
                        if (txtOption.Text != "")
                        {
                            //string qry2 = "USPI_AttendaceDetRpt '" + txtOption.Text + "','" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "','" + Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy") + "'";
                            DataTable DtExecSp = new DataTable();
                            DtExecSp = BL.SelectPunchReportDet(txtOption.Text, "Executesp", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"));
                            MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                            MdlAuto.StrTbName = "Tbl_TempEmpAttendanceDet";
                            MdlAuto.StrKeyFld = "EmployeeCode";
                            strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                            strFormula = ((strFormula1 + "and  ({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;
                        }
                        else if (txtOption.Text == "")
                        {
                            DataTable dtEmpl = new DataTable();
                            dtEmpl = BL.SelectEmployeeMaster("", "", "Fill");
                            for (int i = 0; i < dtEmpl.Rows.Count; i++)
                            {
                                DataTable DtExecSp = new DataTable();
                                DtExecSp = BL.SelectPunchReportDet(dtEmpl.Rows[i]["EmployeeCode"].ToString(), "Executesp", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"));
                                //string qry2 = "USPI_AttendaceDetRpt '" + dtEmpl.Rows[i]["EmployeeCode"].ToString() + "','" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "','" + Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy") + "'";
                            }
                            MdlAuto.StrTbName = "ViwAttendaceDetRpt";
                            MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                            MdlAuto.StrTbName = "Tbl_TempEmpAttendanceDet";
                            strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;

                        }
                    }

                    if (MdlAuto.StrReportVar == "PredisInspection")
                    {
                        String Invoice = txtOption.Text;
                       
                        if (Invoice != "")
                        {
                            //String InvoiceNo = txtOption.Text;
                            string Type = SW.SWGet_Name("ReportName", "Tbl_PredisInspHd", "InvoiceNo", Invoice.ToString());
                            //FrmRptView frmrep1 = new FrmRptView("Reports//Type.rpt", strFormula, "", "", "", 0, "");
                            FrmRptView frmrep1 = new FrmRptView(Type, strFormula, "", "", "", 0, "");
                            frmrep1.Show();
                            return;
                        }


                        else
                        {
                            FrmRptView frmrep1 = new FrmRptView("Reports//PredispatchInsp.rpt", strFormula, "all", "", "", 0, "");
                            frmrep1.Show();
                            return;
                        }
                        DataTable DtFill = new DataTable();
                        DtFill = BL.PredispInspSelect("SelectMgrnInvoice", Invoice, "", "", "", "", "", "");
                        int row = DtFill.Rows.Count;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {

                                if (Convert.ToString(DtFill.Rows[i]["CertNo1"]) != "")
                                {
                                    System.Diagnostics.Process.Start(Convert.ToString(DtFill.Rows[i]["CertNo1"]));
                                }
                                if (Convert.ToString(DtFill.Rows[i]["CertNo2"]) != "")
                                {
                                    System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo2"])));
                                }
                                if (Convert.ToString(DtFill.Rows[i]["CertNo3"]) != "")
                                {
                                    System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo3"])));
                                }
                                if (Convert.ToString(DtFill.Rows[i]["CertNo4"]) != "")
                                {
                                    System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo4"])));
                                }
                                if (Convert.ToString(DtFill.Rows[i]["CertNo5"]) != "")
                                {
                                    System.Diagnostics.Process.Start(Convert.ToString((DtFill.Rows[i]["CertNo5"])));
                                }


                            }
                        }


                    }
                    if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                    {
                        if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                        {

                            if (CmbAccountYear.Text == "Monthly")
                            {
                                //String strFormula = "";
                                if (txtOption.Text != "")
                                {
                                    strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Monthly" + "')";
                                    strFormula = strFormula + " and ({Tbl_MacChkHd.ItemCode}='" + txtOption.Text + "')";
                                }
                                else
                                {
                                    strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Monthly" + "')";
                                }

                                FrmRptView frmreport1 = new FrmRptView("Reports\\MaintanenceChkListMonthly.rpt", strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                                return;
                            }
                            else if (CmbAccountYear.Text == "Weekly")
                            {
                                //String strFormula = "";
                                if (txtOption.Text != "")
                                {

                                    strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Weekly" + "')";
                                    strFormula = strFormula + " and ({Tbl_MacChkHd.ItemCode}='" + txtOption.Text + "')";
                                }
                                else
                                {
                                    strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Weekly" + "')";
                                }
                                FrmRptView frmreport1 = new FrmRptView("Reports\\MaintanenceChkListWeekly.rpt", strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                                return;
                            }

                            else if (CmbAccountYear.Text == "Daily")
                            {
                                //String strFormula = "";
                                if (txtOption.Text != "")
                                {
                                    strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Daily" + "')";
                                    strFormula = strFormula + " and ({Tbl_MacChkHd.ItemCode}='" + txtOption.Text + "')";
                                }
                                else
                                {
                                    strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Daily" + "')";
                                }
                                FrmRptView frmreport1 = new FrmRptView("Reports\\MaintanenceChkListDaily.rpt", strFormula, "Bt", "", "", 0, "");
                                frmreport1.Show();
                                return;
                            }

                        }
                    }

                    if (CmbRptType.Text == "Attendance Register")
                    {
                        if (txtOption.Text != "")
                        {
                            MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                            MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                            MdlAuto.StrKeyFld = "EmployeeCode";
                            strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;

                        }
                        else
                        {
                            string strFormula1 = "";
                            MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                            MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                            MdlAuto.StrKeyFld = "EmployeeCode";
                            strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;

                        }
                    }
                   
                    if (CmbRptType.Text == "Employee Attendance")
                    {
                        if (txtOption.Text != "")
                        {
                            string strFormula1 = "";
                            MdlAuto.StrRptName1 = "AttendanceEmployeeDate.rpt";
                            MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                            MdlAuto.StrKeyFld = "EmployeeCode";
                            strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                            strFormula = ((strFormula1 + "and  ({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";

                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployeeDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;

                        }
                        else
                        {
                            string strFormula1 = "";
                            MdlAuto.StrRptName1 = "AttendanceEmployee.rpt";
                            MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                            MdlAuto.StrKeyFld = "EmployeeCode";
                            strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployee.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;
                        }
                    }
                }
                if (MdlAuto.StrReportVar == "SalaryTransferBank")
                {
                    if (CmbAccountYear.Text == "SalaryTransferBank" || CmbAccountYear.Text == "VPPPayable" || CmbAccountYear.Text == "LTAProcess" || CmbAccountYear.Text == "MedicalProcess")
                    {
                        if (CmbAccountYear.Text == "SalaryTransferBank")
                        {
                            String strFormula = "";
                            if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                            {
                                strFormula = ("({Tbl_SalaryProcessCheck.PMonth} = '") + CmbMonth.Text + "')";
                                strFormula = strFormula + " and ({Tbl_SalaryProcessCheck.PYear}=" + TxtYear.Text + ")";
                                strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}='" + txtOption.Text + "')";
                            }
                            else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                            {
                                strFormula = ("({Tbl_SalaryProcessCheck.PMonth} = '") + CmbMonth.Text + "')";
                                strFormula = strFormula + " and ({Tbl_SalaryProcessCheck.PYear}=" + TxtYear.Text + ")";
                                strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}<>'')";
                            }
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "VPPPayable")
                        {
                            String strFormula = "";
                            strFormula = ("({Tbl_VppEligibleHd.AccountYear} = '") + TxtYear.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\VPP Payable.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "LTAProcess")
                        {
                            String strFormula = "";
                            strFormula = ("({Tbl_VppEligibleHd.AccountYear} = '") + TxtYear.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\LTAProcess.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "MedicalProcess")
                        {
                            String strFormula = "";
                            strFormula = ("({Tbl_VppEligibleHd.AccountYear} = '") + TxtYear.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\MedicalProcess.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }

                    }
                    else if (CmbMonth.Text == "" && TxtYear.Text != "")
                    {
                        MessageBox.Show("Please Select Month ", CompanyName);
                        return;
                    }

                }
                if (MdlAuto.StrReportVar == "GateInwardSupplier")
                {
                    if (MdlAuto.StrReportVar == "GateInwardSupplier" || MdlAuto.StrReportVar == "GateInwardCustomer" || MdlAuto.StrReportVar == "GateInwardRetGRN" || MdlAuto.StrReportVar == "GateInwardSubContractor" || MdlAuto.StrReportVar == "GateInwardBoth" || MdlAuto.StrReportVar == "GateInwardSalesReturn")
                    {
                        //if (CmbAccountYear.Text == "GateInwardSupplier")
                        //{
                        //    String strFormula = "";
                        //    if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                        //    {
                        //        strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                        //        strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                        //        strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}='" + txtOption.Text + "')";
                        //    }
                        //    else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                        //    {
                        //        strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                        //        strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                        //        strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}<>'')";
                        //    }
                        //    FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        //    frmreport1.Show();
                        //    return;
                        //}
                        if (CmbAccountYear.Text == "GateInwardSupplier")
                        {
                            String strFormula = "";
                            if (txtOption.Text != "")
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Supplier" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Supplier" + "')";
                            }
                            //strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}='" + txtOption.Text + "')";
                          // strFormula = ("({Tbl_GateInward.vendorType == 'Supplier'})");
                            //strFormula = "select * from Tbl_GateInward where vendorType= 'Supplier'";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardSupplier.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "GateInwardCustomer")
                        {
                            String strFormula = "";
                            if (txtOption.Text != "")
                            {
                                //strFormula = ("({Tbl_GateInward.vendorType = Customer})");
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Customer" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Customer" + "')";
                            }
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardCustomer.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "GateInwardRetGRN")
                        {
                            String strFormula = "";
                            if (txtOption.Text != "")
                            {

                                // strFormula = ("({Tbl_GateInward.vendorType = Retunable GRN})");
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Retunable GRN" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Retunable GRN" + "')";
                            }
                            //strFormula = ("({Tbl_VppEligibleHd.AccountYear} = '") + TxtYear.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardRetGRN.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "GateInwardSubContractor")
                        {
                            String strFormula = "";
                            if (txtOption.Text != "")
                            {
                                //strFormula = ("({Tbl_GateInward.vendorType = SubContractor})");
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "SubContractor" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "SubContractor" + "')";
                            }
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardSupplier.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "GateInwardBoth")
                        {
                            String strFormula = "";
                            //strFormula = ("({Tbl_GateInward.vendorType = Both})");
                            if (txtOption.Text != "")
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Both" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Both" + "')";
                            }
                            //strFormula = ("({Tbl_VppEligibleHd.AccountYear} = '") + TxtYear.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardSupplier.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "GateInwardSalesReturn")
                        {
                            String strFormula = "";
                            if (txtOption.Text != "")
                            {
                                //strFormula = ("({Tbl_GateInward.vendorType = Sales Return})");
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Sales Return" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Sales Return" + "')";
                            }
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardCustomer.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        
                    }
                    else if (CmbAccountYear.Text == "")
                    {
                        MessageBox.Show("Please Select any one Type ", CompanyName);
                        return;
                    }

                }

                //if (MdlAuto.StrReportVar == "SalaryTransferBank")
                //{
                //    String strFormula = "";
                //    if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                //    {
                //        strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                //        strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                //        strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}='" + txtOption.Text + "')";
                //    }
                //    else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                //    {
                //        strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                //        strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                //        strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}<>'')";
                //    }
                //    FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                //    frmreport1.Show();
                //    return;
                //}

                if (MdlAuto.StrReportVar == "EmpJoinDet")
                {
                    String strFormula = "";
                    if (CmbMonth.Text != "" && TxtYear.Text != "")
                    {
                        strFormula = ("({ViwEmpMonth.MonthOfJoin} = '") + CmbMonth.Text + "')";
                        strFormula = strFormula + " and ({ViwEmpMonth.YearOfJoin}='" + TxtYear.Text + "')";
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
                if (MdlAuto.StrReportVar == "EmpOTWekDet")
                {
                    String strFormula = "";
                    if (CmbMonth.Text != "" && TxtYear.Text != "")
                    {
                        // Month uses single quotes because it is a string
                        strFormula = "({views_MonthlyWeeklyOTSummary.MonthName} = '" + CmbMonth.Text + "')";

                        // Year does NOT use single quotes because it is a number
                        strFormula = strFormula + " and ({views_MonthlyWeeklyOTSummary.Year}=" + TxtYear.Text + ")";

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


                             
                if (MdlAuto.StrReportVar == "EmpBirthDet")
                {
                    String strFormula = "";
                    if (CmbMonth.Text != "")
                    {
                        strFormula = ("({ViwBirthMonth.BirthMonth} = '") + CmbMonth.Text + "')";

                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }

                    else if (CmbMonth.Text == "")
                    {
                        MessageBox.Show("Please Select Month ", CompanyName);
                        return;
                    }

                }

                if (MdlAuto.StrReportVar == "LeaveCal")
                {
                    String strFormula = "";
                    if (CmbMonth.Text != "" && TxtYear.Text != "")
                    {
                        strFormula = ("({viwLeaveCalendarRPt.LeaveMonth} = '") + CmbMonth.Text + "')";
                        strFormula = strFormula + " and ({viwLeaveCalendarRPt.LeaveCalanderYear}=" + TxtYear.Text + ")";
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

                //if (MdlAuto.StrReportVar == "SubGrn")
                //{
                //    if (OptParticular.Checked == true)
                //    {
                //        if (txtOption.Text != "")
                //        {
                //            FrmRptView FrmRptView = new FrmRptView("Reports//MobileHist.rpt", strFormula, "Bt", "", "", 0, "Mobile History");
                //            FrmRptView.Show();
                //            return;
                //        }
                //        else
                //        {
                //            MessageBox.Show("Please select the Code",SW.strCompanyName);
                //        }

                //    }
                //}


                if (MdlAuto.StrReportVar == "MobileDet")
                
                {
                    if (ChkCumulative.Checked == true)
                    {
                        String strFormula = "";
                        if (txtBased.Text != "")
                        {
                            strFormula = ("({Tbl_MobileDetails.MobileNo} = '") + txtBased.Text + "')";
                            FrmRptView FrmRptView = new FrmRptView("Reports//MobileHist.rpt", strFormula, "Bt", "", "", 0, "Mobile History");
                            FrmRptView.Show();
                            return;

                        }
                    }
                    else
                    {
                        String strFormula = "";
                        if (txtOption.Text != "" && txtBased.Text == "" && TxtBase2.Text == "")
                        {
                            strFormula = ("({Tbl_MobileDetails.DepartmentCode} = '") + txtOption.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        if (txtOption.Text == "" && txtBased.Text != "" && TxtBase2.Text == "")
                        {
                            strFormula = ("({Tbl_MobileDetails.MobileNo} = '") + txtBased.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        if (txtOption.Text == "" && txtBased.Text != "" && TxtBase2.Text == "")
                        {
                            strFormula = ("({Tbl_MobileDetails.EmployeeCode} = '") + TxtBase2.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        if (txtOption.Text != "" && txtBased.Text != "" && TxtBase2.Text == "")
                        {
                            strFormula = ("({Tbl_MobileDetails.DepartmentCode} = '") + txtOption.Text + "')";
                            strFormula = strFormula + " and ({Tbl_MobileDetails.MobileNo}='" + txtBased.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        if (txtOption.Text != "" && txtBased.Text == "" && TxtBase2.Text != "")
                        {
                            strFormula = ("({Tbl_MobileDetails.DepartmentCode} = '") + txtOption.Text + "')";
                            strFormula = strFormula + " and ({Tbl_MobileDetails.EmployeeCode}='" + TxtBase2.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        if (txtOption.Text == "" && txtBased.Text != "" && TxtBase2.Text != "")
                        {
                            strFormula = ("({Tbl_MobileDetails.MobileNo} = '") + txtBased.Text + "')";
                            strFormula = strFormula + " and ({Tbl_MobileDetails.EmployeeCode}='" + TxtBase2.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        if (txtOption.Text != "" && txtBased.Text != "" && TxtBase2.Text != "")
                        {
                            strFormula = ("({Tbl_MobileDetails.DepartmentCode} = '") + txtOption.Text + "')";
                            strFormula = strFormula + " and ({Tbl_MobileDetails.MobileNo}='" + txtBased.Text + "')";
                            strFormula = strFormula + " and ({Tbl_MobileDetails.EmployeeCode}='" + TxtBase2.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        if (txtOption.Text == "" && txtBased.Text == "" && TxtBase2.Text == "")
                        {
                            FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, "", "Bt", "", "", 0, "");
                            frmrep.Show();
                            return;

                        }
                    }
                }
                if (MdlAuto.StrReportVar == "WeeklySplit")
                {
                    if (CmbMonth.SelectedIndex == -1)
                    {
                        MessageBox.Show("Please Select From Month!");
                        CmbMonth.Focus();
                        return;
                    }

                    if (cmbBxfy.SelectedIndex == -1)
                    {
                        MessageBox.Show("Please Select From Year!");
                        cmbBxfy.Focus();
                        return;
                    }

                    if (cmbBxToMnth.SelectedIndex == -1)
                    {
                        MessageBox.Show("Please Select To Month!");
                        cmbBxToMnth.Focus();
                        return;
                    }

                    if (cmbBxty.SelectedIndex == -1)
                    {
                        MessageBox.Show("Please Select To Year!");
                        cmbBxty.Focus();
                        return;
                    }


                    int fromMonth = CmbMonth.SelectedIndex + 1;
                    int toMonth = cmbBxToMnth.SelectedIndex + 1;

                    int fromYear = Convert.ToInt32(cmbBxfy.Text);
                    int toYear = Convert.ToInt32(cmbBxty.Text);

                    bool isWeekly = ChkCumulative.Checked;
                    string empCode = txtBased.Text.Trim();




                    MdlAuto.StrFromMonth = CmbMonth.Text;
                    MdlAuto.StrToMonth = cmbBxToMnth.Text;
                    MdlAuto.StrFromYear = cmbBxfy.Text;
                    MdlAuto.StrToYear = cmbBxty.Text;
                    MdlAuto.StrEmpCode = empCode;


                    int fromKey = fromYear * 100 + fromMonth;
                    int toKey = toYear * 100 + toMonth;

                    string strFormula =
                        "{vw_weeklyOT_Final4.SortKey} >= " + fromKey +
                        " AND {vw_weeklyOT_Final4.SortKey} <= " + toKey;


                    if (isWeekly)
                    {
                        strFormula += " AND {vw_weeklyOT_Final4.Weekly} = 1";
                    }
                    else

                    //strFormula += " AND ({vw_weeklyOT_Final4.Weekly} = 0 OR IsNull({vw_weeklyOT_Final4.Weekly}))";
                    {
                        strFormula += " AND (IsNull({vw_weeklyOT_Final4.Weekly}) OR {vw_weeklyOT_Final4.Weekly} = 0)";
                    }


                    if (!string.IsNullOrEmpty(empCode))
                    {
                        strFormula += " AND {vw_weeklyOT_Final4.EmployeeCode} = '" + empCode.Replace("'", "''") + "'";
                    }


                    MdlAuto.boolvar = true;

                    //FrmRptView frmrep = new FrmRptView(
                    //    MdlAuto.StrRptName,
                    //    strFormula,
                    //    "ALL",
                    //    "",
                    //    "",
                    //    0,
                    //    "From: " + CmbMonth.Text + " " + cmbBxfy.Text +
                    //    " To: " + cmbBxToMnth.Text + " " + cmbBxty.Text
                    //);

                    string titleStr = CmbMonth.Text + "|" +
                                      cmbBxfy.Text + "|" +
                                      cmbBxToMnth.Text + "|" +
                                      cmbBxty.Text + "|" +
                                      empCode;

                    FrmRptView frmrep = new FrmRptView(
                        MdlAuto.StrRptName,
                        strFormula,
                        "ALL",
                        "",
                        "",
                        0,
                        titleStr
                    );

                    frmrep.Show();
                    MdlAuto.boolvar = false;

                    return;
                }

                //if (MdlAuto.StrReportVar == "WeeklySplitSummary")
                //{
                  //  if (CmbMonth.SelectedIndex == -1)
                  //  {
                  //      MessageBox.Show("Please Select From Month!");
                  //      CmbMonth.Focus();
                  //      return;
                  //  }

                  //  if (cmbBxfy.SelectedIndex == -1)
                  //  {
                  //      MessageBox.Show("Please Select From Year!");
                  //      cmbBxfy.Focus();
                  //      return;
                  //  }

                  //  if (cmbBxToMnth.SelectedIndex == -1)
                  //  {
                  //      MessageBox.Show("Please Select To Month!");
                  //      cmbBxToMnth.Focus();
                  //      return;
                  //  }

                  //  if (cmbBxty.SelectedIndex == -1)
                  //  {
                  //      MessageBox.Show("Please Select To Year!");
                  //      cmbBxty.Focus();
                  //      return;
                  //  }


                  //  int fromMonth = CmbMonth.SelectedIndex + 1;
                  //  int toMonth = cmbBxToMnth.SelectedIndex + 1;

                  //  int fromYear = Convert.ToInt32(cmbBxfy.Text);
                  //  int toYear = Convert.ToInt32(cmbBxty.Text);

                  // // bool isWeekly = ChkCumulative.Checked;
                  //  string empCode = txtBased.Text.Trim();




                  //  MdlAuto.StrFromMonth = CmbMonth.Text;
                  //  MdlAuto.StrToMonth = cmbBxToMnth.Text;
                  //  MdlAuto.StrFromYear = cmbBxfy.Text;
                  //  MdlAuto.StrToYear = cmbBxty.Text;
                  //  MdlAuto.StrEmpCode = empCode;


                  //  int fromKey = fromYear * 100 + fromMonth;
                  //  int toKey = toYear * 100 + toMonth;

                  //  string strFormula =
                  //      "{vw_WeeklyOT_CrossTab.MonthNo} >= " + fromKey +
                  //      " AND {vw_WeeklyOT_CrossTab.MonthNo} <= " + toKey;


                  //  //if (isWeekly)
                  //  //{
                  //  //    strFormula += " AND {vw_weeklyOT_Final4.Weekly} = 1";
                  //  //}
                  //  //else

                  //  ////strFormula += " AND ({vw_weeklyOT_Final4.Weekly} = 0 OR IsNull({vw_weeklyOT_Final4.Weekly}))";
                  //  //{
                  ////  strFormula += " AND (IsNull({vw_WeeklyOT_CrossTab.Weekly}) OR {vw_WeeklyOT_CrossTab.Weekly} = 0)";
                  //  //}


                  //  //if (!string.IsNullOrEmpty(empCode))
                  //  //{
                  //  //    strFormula += " AND {vw_weeklyOT_Final4.EmployeeCode} = '" + empCode.Replace("'", "''") + "'";
                  //  //}


                  //  MdlAuto.boolvar = true;

                  //  //FrmRptView frmrep = new FrmRptView(
                  //  //    MdlAuto.StrRptName,
                  //  //    strFormula,
                  //  //    "ALL",
                  //  //    "",
                  //  //    "",
                  //  //    0,
                  //  //    "From: " + CmbMonth.Text + " " + cmbBxfy.Text +
                  //  //    " To: " + cmbBxToMnth.Text + " " + cmbBxty.Text
                  //  //);

                  //  string titleStr = CmbMonth.Text + "|" +
                  //                    cmbBxfy.Text + "|" +
                  //                    cmbBxToMnth.Text + "|" +
                  //                    cmbBxty.Text;// +"|" +
                  //                   // empCode;

                  //  FrmRptView frmrep = new FrmRptView(
                  //      MdlAuto.StrRptName,
                  //      strFormula,
                  //      "ALL",
                  //      "",
                  //      "",
                  //      0,
                  //      titleStr
                  //  );

                  //  frmrep.Show();
                  //  MdlAuto.boolvar = false;

                  //  return;
                    //if (CmbMonth.SelectedIndex == -1)
                    //{
                    //    MessageBox.Show("Please Select From Month!");
                    //    CmbMonth.Focus();
                    //    return;
                    //}

                    //if (cmbBxfy.SelectedIndex == -1)
                    //{
                    //    MessageBox.Show("Please Select From Year!");
                    //    cmbBxfy.Focus();
                    //    return;
                    //}

                    //if (cmbBxToMnth.SelectedIndex == -1)
                    //{
                    //    MessageBox.Show("Please Select To Month!");
                    //    cmbBxToMnth.Focus();
                    //    return;
                    //}

                    //if (cmbBxty.SelectedIndex == -1)
                    //{
                    //    MessageBox.Show("Please Select To Year!");
                    //    cmbBxty.Focus();
                    //    return;
                    //}


                    //int fromMonth = CmbMonth.SelectedIndex + 1;
                    //int toMonth = cmbBxToMnth.SelectedIndex + 1;

                    //int fromYear = Convert.ToInt32(cmbBxfy.Text);
                    //int toYear = Convert.ToInt32(cmbBxty.Text);

                    //bool isWeekly = ChkCumulative.Checked;
                    //string empCode = txtBased.Text.Trim();




                    //MdlAuto.StrFromMonth = CmbMonth.Text;
                    //MdlAuto.StrToMonth = cmbBxToMnth.Text;
                    //MdlAuto.StrFromYear = cmbBxfy.Text;
                    //MdlAuto.StrToYear = cmbBxty.Text;
                    //MdlAuto.StrEmpCode = empCode;


                    //int fromKey = fromYear * 100 + fromMonth;
                    //int toKey = toYear * 100 + toMonth;

                    //string strFormula =
                    //    "{vw_weeklyOT_Final4.SortKey} >= " + fromKey +
                    //    " AND {vw_weeklyOT_Final4.SortKey} <= " + toKey;


                    //if (isWeekly)
                    //{
                    //    strFormula += " AND {vw_weeklyOT_Final4.Weekly} = 1";
                    //}
                    //else

                    ////strFormula += " AND ({vw_weeklyOT_Final4.Weekly} = 0 OR IsNull({vw_weeklyOT_Final4.Weekly}))";
                    //{
                    //    strFormula += " AND (IsNull({vw_weeklyOT_Final4.Weekly}) OR {vw_weeklyOT_Final4.Weekly} = 0)";
                    //}


                    //if (!string.IsNullOrEmpty(empCode))
                    //{
                    //    strFormula += " AND {vw_weeklyOT_Final4.EmployeeCode} = '" + empCode.Replace("'", "''") + "'";
                    //}


                    //MdlAuto.boolvar = true;


                    //string titleStr = CmbMonth.Text + "|" +
                    //                  cmbBxfy.Text + "|" +
                    //                  cmbBxToMnth.Text + "|" +
                    //                  cmbBxty.Text + "|" +
                    //                  empCode;

                    //FrmRptView frmrep = new FrmRptView(
                    //    MdlAuto.StrRptName,
                    //    strFormula,
                    //    "ALL",
                    //    "",
                    //    "",
                    //    0,
                    //    titleStr
                    //);

                    //frmrep.Show();
                    //MdlAuto.boolvar = false;

                    //return;
                    if (MdlAuto.StrReportVar == "WeeklySplitSummary")
                    {
                       
                        if (CmbMonth.SelectedIndex == -1)
                        {
                            MessageBox.Show("Please Select From Month!");
                            CmbMonth.Focus();
                            return;
                        }

                        if (cmbBxfy.SelectedIndex == -1)
                        {
                            MessageBox.Show("Please Select From Year!");
                            cmbBxfy.Focus();
                            return;
                        }

                        if (cmbBxToMnth.SelectedIndex == -1)
                        {
                            MessageBox.Show("Please Select To Month!");
                            cmbBxToMnth.Focus();
                            return;
                        }

                        if (cmbBxty.SelectedIndex == -1)
                        {
                            MessageBox.Show("Please Select To Year!");
                            cmbBxty.Focus();
                            return;
                        }

                        
                        int fromMonth = CmbMonth.SelectedIndex + 1;
                        int toMonth = cmbBxToMnth.SelectedIndex + 1;
                        int fromYear = Convert.ToInt32(cmbBxfy.Text);
                        int toYear = Convert.ToInt32(cmbBxty.Text);
                        string empCode = txtBased.Text.Trim();

                        MdlAuto.StrFromMonth = CmbMonth.Text;
                        MdlAuto.StrToMonth = cmbBxToMnth.Text;
                        MdlAuto.StrFromYear = cmbBxfy.Text;
                        MdlAuto.StrToYear = cmbBxty.Text;
                        MdlAuto.StrEmpCode = empCode;

                       
                        int fromKey = fromYear * 100 + fromMonth;  
                        int toKey = toYear * 100 + toMonth;    

                      
                        string strFormula =
                            "{RptWeek.SortKey} >= " + fromKey +
                            " AND {RptWeek.SortKey} <= " + toKey;

                        if (!string.IsNullOrEmpty(empCode))
                        {
                            strFormula += " AND {RptWeek.EmployeeCode} = '"
                                          + empCode.Replace("'", "''") + "'";
                        }

                       
                        MdlAuto.boolvar = true;

                        string titleStr = CmbMonth.Text + "|" +
                                          cmbBxfy.Text + "|" +
                                          cmbBxToMnth.Text + "|" +
                                          cmbBxty.Text + "|" +
                                          empCode;

                        FrmRptView frmrep = new FrmRptView(
                            MdlAuto.StrRptName,
                            strFormula,
                            "ALL",
                            "",
                            "",
                            0,
                            titleStr
                        );

                        frmrep.Show();
                        MdlAuto.boolvar = false;
                        return;
                    }
                

                if (MdlAuto.StrReportVar == "InvoiceRet")
                {
                    if (MdlAuto.CompanyName == "MK AUTOCOMPONENTS PVT LTD" || MdlAuto.CompanyName == "GOKUL AUTOTECH PVT LTD" || MdlAuto.CompanyName == "METALLIC BELLOWS (INDIA) PVT.LTD.")
                    {
                        String S = SW.SWGet_Name("SignPassWord", "Tbl_InvoiceSettingScreen", "1", "1");
                        if (S == "Yes")
                        {
                            groupBox3.Visible = true;
                        }
                        else
                        {
                            groupBox3.Visible = false;
                        }
                        DataTable dt = new DataTable();
                        DataTable dt1 = new DataTable();
                        dt = BL.PassWord("SelectHd","");
                        if (dt.Rows.Count > 0)
                        {
                            DataTable DtData7 = new DataTable();
                            DtData7.Columns.Add(new DataColumn("PassWord", typeof(String)));
                            DRow = DtData7.NewRow();
                            DRow["PassWord"] = Convert.ToString(TxtPassWord.Text);
                            DtData7.Rows.Add(DRow);
                            dt1 = BL.PassWordScreen("PassWord", DtData7);

                            if (dt.Rows[0]["PASS_WORD"].ToString() == dt1.Rows[0]["PassWord"].ToString())
                            {
                                SW.SWUpdate("Tbl_Password", "CHR", "1");

                            }
                            else
                            {
                                SW.SWUpdate("Tbl_Password", "CHR", "0");

                            }
                        }
                    }

                    if (CmbAccountYear.SelectedIndex != -1)
                    {
                        ReportName = SW.SWGet_Name("PreviewReportName", "Tbl_InvoiceSettingScreen", "InvoiceType", CmbAccountYear.Text);
                        if (ReportName != "")
                        {
                            if (OptAll.Checked == true)
                            {
                                String strFormula = "";
                                MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                frmrep.Show();
                                return;
                            }
                            else if (OptParticular.Checked == true)
                            {


                                String strFormula = "";
                                if (txtOption.Text == "" && txtBased.Text == "")
                                {
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                                if (txtOption.Text == "" && txtBased.Text != "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.LocationCode} = '") + txtOption.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    if (CmbAccountYear.Text == "Supplementry")
                                    {
                                        MdlAuto.StrRptName = "Reports//InvoiceSupplementryAnnexure.rpt";
                                        FrmRptView frmrep1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                        frmrep1.Show();
                                    }
                                    return;

                                }
                                if (txtOption.Text != "" && txtBased.Text == "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.InvoiceNo} = '") + txtBased.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                                if (txtOption.Text != "" && txtBased.Text != "")
                                {

                                    strFormula = ("({Tbl_InvoiceHd1.LocationCode} = '") + txtOption.Text + "')";
                                    strFormula = strFormula + " and ({Tbl_InvoiceHd1.InvoiceNo}='" + txtBased.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();

                                    if (CmbAccountYear.Text == "Supplementry")
                                    {
                                        MdlAuto.StrRptName = "Reports//InvoiceSupplementryAnnexure.rpt";
                                        FrmRptView frmrep1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                        frmrep1.Show();
                                    }
                                    return;
                                }
                            }
                            else if (OptBetweenDates.Checked == true)
                            {
                                String strFormula = "";
                                if (txtOption.Text == "" && txtBased.Text == "")
                                {
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                                if (txtOption.Text == "" && txtBased.Text != "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.LocationCode} = '") + txtOption.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    if (CmbAccountYear.Text == "Supplementry")
                                    {
                                        MdlAuto.StrRptName = "Reports//InvoiceSupplementryAnnexure.rpt";
                                        FrmRptView frmrep1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                        frmrep1.Show();
                                    }
                                    return;
                                }
                                if (txtOption.Text != "" && txtBased.Text == "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.InvoiceNo} = '") + txtBased.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                                if (txtOption.Text != "" && txtBased.Text != "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.LocationCode} = '") + txtOption.Text + "')";
                                    strFormula = strFormula + " and ({Tbl_InvoiceHd1.InvoiceNo}='" + txtBased.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    if (CmbAccountYear.Text == "Supplementry")
                                    {
                                        MdlAuto.StrRptName = "Reports//InvoiceSupplementryAnnexure.rpt";
                                        FrmRptView frmrep1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                        frmrep1.Show();
                                    }
                                    return;
                                }

                            }
                        }
                        else
                        {
                            MdlAuto.StrRptName = "Reports//InvoiceNew3.rpt";
                        }
                    }


                    else
                    {

                        MdlAuto.StrRptName = "Reports//InvoiceNew3.rpt";
                    }

                }

                groupBox3.Visible = false;
                #endregion
                                
                if (ValidateThis())
                {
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

                #region Other Reprots

                if (MdlAuto.StrReportVar == "Attendance")
                {
                    if (CmbRptType.Text == "")
                    {
                        MessageBox.Show("Report type should not be empty");
                        return;
                    }

                    DateTime stdate = Convert.ToDateTime(txtdtfrom.Text);
                    DateTime enddate = Convert.ToDateTime(txtdtto.Text);
                    string strFormula = "";
                    if (CmbRptType.Text == "Punch Report")
                    {
                        DataTable dtDelete = new DataTable();
                        dtDelete = BL.SelectPunchReportDet("", "DeleteTempTable","", "");
                        //string qrydel = "Delete from Tbl_TempEmpAttendanceDet";
                        string strFormula1 = "";
                        if (txtOption.Text != "")
                        {
                            //string qry2 = "USPI_AttendaceDetRpt '" + txtOption.Text + "','" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "','" + Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy") + "'";
                            DataTable DtExecSp = new DataTable();
                            DtExecSp = BL.SelectPunchReportDet(txtOption.Text, "Executesp", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"));
                            MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                            MdlAuto.StrTbName = "Tbl_TempEmpAttendanceDet";
                            MdlAuto.StrKeyFld = "EmployeeCode";
                            strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                            strFormula = ((strFormula1 + "and  ({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;
                        }
                        if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                        {
                            if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                            {

                                if (CmbAccountYear.Text == "Monthly")
                                {
                                    //String strFormula = "";
                                    if (txtOption.Text != "")
                                    {
                                        strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Monthly" + "')";
                                        strFormula = strFormula + " and ({Tbl_MacChkHd.ItemCode}='" + txtOption.Text + "')";
                                    }
                                    else
                                    {
                                        strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Monthly" + "')";
                                    }

                                    FrmRptView frmreport1 = new FrmRptView("Reports\\MaintanenceChkListMonthly.rpt", strFormula, "Bt", "", "", 0, "");
                                    frmreport1.Show();
                                    return;
                                }
                                else if (CmbAccountYear.Text == "Weekly")
                                {
                                    //String strFormula = "";
                                    if (txtOption.Text != "")
                                    {

                                        strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Weekly" + "')";
                                        strFormula = strFormula + " and ({Tbl_MacChkHd.ItemCode}='" + txtOption.Text + "')";
                                    }
                                    else
                                    {
                                        strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Weekly" + "')";
                                    }
                                    FrmRptView frmreport1 = new FrmRptView("Reports\\MaintanenceChkListWeekly.rpt", strFormula, "Bt", "", "", 0, "");
                                    frmreport1.Show();
                                    return;
                                }

                                else if (CmbAccountYear.Text == "Daily")
                                {
                                    //String strFormula = "";
                                    if (txtOption.Text != "")
                                    {
                                        strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Daily" + "')";
                                        strFormula = strFormula + " and ({Tbl_MacChkHd.ItemCode}='" + txtOption.Text + "')";
                                    }
                                    else
                                    {
                                        strFormula = ("({Tbl_MacChkHd.SchType} = '") + "Daily" + "')";
                                    }
                                    FrmRptView frmreport1 = new FrmRptView("Reports\\MaintanenceChkListDaily.rpt", strFormula, "Bt", "", "", 0, "");
                                    frmreport1.Show();
                                    return;
                                }

                            }
                        }
                        else if (txtOption.Text == "")
                        {
                            DataTable dtEmpl = new DataTable();
                            dtEmpl = BL.SelectEmployeeMaster("", "", "Fill");
                            for (int i = 0; i < dtEmpl.Rows.Count; i++)
                            {
                                DataTable DtExecSp = new DataTable();
                                DtExecSp = BL.SelectPunchReportDet(dtEmpl.Rows[i]["EmployeeCode"].ToString(), "Executesp", Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy"));
                                //string qry2 = "USPI_AttendaceDetRpt '" + dtEmpl.Rows[i]["EmployeeCode"].ToString() + "','" + Convert.ToDateTime(txtdtfrom.Text).ToString("dd/MM/yyyy") + "','" + Convert.ToDateTime(txtdtto.Text).ToString("dd/MM/yyyy") + "'";
                            }
                            MdlAuto.StrTbName = "ViwAttendaceDetRpt";
                            MdlAuto.StrRptName1 = "AttendanceDet.rpt";
                            MdlAuto.StrTbName = "Tbl_TempEmpAttendanceDet";
                            strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDet.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;

                        }
                    }
                    if (CmbRptType.Text == "Attendance Register")
                    {
                        if (txtOption.Text != "")
                        {
                            MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                            MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                            MdlAuto.StrKeyFld = "EmployeeCode";
                            strFormula = (("({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";
                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;

                        }
                        else
                        {
                            string strFormula1 = "";
                            MdlAuto.StrRptName1 = "AttendanceDate.rpt";
                            MdlAuto.StrTbName = "ViwEmployeeAttendanceDet";
                            MdlAuto.StrKeyFld = "EmployeeCode";
                            strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceDate.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;

                        }
                    }
                    if (CmbRptType.Text == "Employee Attendance")
                    {
                        if (txtOption.Text != "")
                        {
                            string strFormula1 = "";
                            MdlAuto.StrRptName1 = "AttendanceEmployeeDate.rpt";
                            MdlAuto.StrTbName = "ViwEmployeeAttendanceDateDet";
                            MdlAuto.StrKeyFld = "EmployeeCode";
                            strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                            strFormula = ((strFormula1 + "and  ({" + MdlAuto.StrTbName + ".") + MdlAuto.StrKeyFld + "} = '") + txtOption.Text + "')";

                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployeeDate.rpt", strFormula, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;

                        }
                        else
                        {
                            string strFormula1 = "";
                            MdlAuto.StrRptName1 = "AttendanceEmployee.rpt";
                            MdlAuto.StrTbName = "Tbl_Attendance";
                            MdlAuto.StrKeyFld = "EmployeeCode";
                            strFormula1 = ("{" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} >=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {" + MdlAuto.StrTbName + "." + MdlAuto.StrDateFld + "} <=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00)");
                            FrmRptView FrmRptView = new FrmRptView("Reports//AttendanceEmployee.rpt", strFormula1, "Bt", "", "", 0, "CSV");
                            FrmRptView.Show();
                            return;
                        }
                    }
                }
                if (MdlAuto.StrReportVar == "SalaryTransferBank")
                {
                    if (CmbAccountYear.Text == "SalaryTransferBank" || CmbAccountYear.Text == "VPPPayable" || CmbAccountYear.Text == "LTAProcess" || CmbAccountYear.Text == "MedicalProcess")
                    {
                        if (CmbAccountYear.Text == "SalaryTransferBank")
                        {
                            String strFormula = "";
                            if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                            {
                                strFormula = ("({Tbl_SalaryProcessCheck.PMonth} = '") + CmbMonth.Text + "')";
                                strFormula = strFormula + " and ({Tbl_SalaryProcessCheck.PYear}=" + TxtYear.Text + ")";
                                strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}='" + txtOption.Text + "')";
                            }
                            else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                            {
                                strFormula = ("({Tbl_SalaryProcessCheck.PMonth} = '") + CmbMonth.Text + "')";
                                strFormula = strFormula + " and ({Tbl_SalaryProcessCheck.PYear}=" + TxtYear.Text + ")";
                                strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}<>'')";
                            }
                            FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "VPPPayable")
                        {
                            String strFormula = "";
                            strFormula = ("({Tbl_VppEligibleHd.AccountYear} = '") + TxtYear.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\VPP Payable.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "LTAProcess")
                        {
                            String strFormula = "";
                            strFormula = ("({Tbl_VppEligibleHd.AccountYear} = '") + TxtYear.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\LTAProcess.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "MedicalProcess")
                        {
                            String strFormula = "";
                            strFormula = ("({Tbl_VppEligibleHd.AccountYear} = '") + TxtYear.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\MedicalProcess.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }

                    }

                }
                if (MdlAuto.StrReportVar == "GateInwardSupplier")
                {
                    if (MdlAuto.StrReportVar == "GateInwardSupplier" || MdlAuto.StrReportVar == "GateInwardCustomer" || MdlAuto.StrReportVar == "GateInwardRetGRN" || MdlAuto.StrReportVar == "GateInwardSubContractor" || MdlAuto.StrReportVar == "GateInwardBoth" || MdlAuto.StrReportVar == "GateInwardSalesReturn")
                    {
                        //if (CmbAccountYear.Text == "GateInwardSupplier")
                        //{
                        //    String strFormula = "";
                        //    if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                        //    {
                        //        strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                        //        strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                        //        strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}='" + txtOption.Text + "')";
                        //    }
                        //    else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                        //    {
                        //        strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                        //        strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                        //        strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}<>'')";
                        //    }
                        //    FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        //    frmreport1.Show();
                        //    return;
                        //}
                        if (CmbAccountYear.Text == "GateInwardSupplier")
                        {
                            String strFormula = "";
                            if (txtOption.Text != "")
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Supplier" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Supplier" + "')";
                            }
                            //strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}='" + txtOption.Text + "')";
                            // strFormula = ("({Tbl_GateInward.vendorType == 'Supplier'})");
                            //strFormula = "select * from Tbl_GateInward where vendorType= 'Supplier'";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardSupplier.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "GateInwardCustomer")
                        {
                            String strFormula = "";
                            if (txtOption.Text != "")
                            {
                                //strFormula = ("({Tbl_GateInward.vendorType = Customer})");
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Customer" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Customer" + "')";
                            }
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardCustomer.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "GateInwardRetGRN")
                        {
                            String strFormula = "";
                            if (txtOption.Text != "")
                            {

                                // strFormula = ("({Tbl_GateInward.vendorType = Retunable GRN})");
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Retunable GRN" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Retunable GRN" + "')";
                            }
                            //strFormula = ("({Tbl_VppEligibleHd.AccountYear} = '") + TxtYear.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardRetGRN.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "GateInwardSubContractor")
                        {
                            String strFormula = "";
                            if (txtOption.Text != "")
                            {
                                //strFormula = ("({Tbl_GateInward.vendorType = SubContractor})");
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "SubContractor" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "SubContractor" + "')";
                            }
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardSupplier.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "GateInwardBoth")
                        {
                            String strFormula = "";
                            //strFormula = ("({Tbl_GateInward.vendorType = Both})");
                            if (txtOption.Text != "")
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Both" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Both" + "')";
                            }
                            //strFormula = ("({Tbl_VppEligibleHd.AccountYear} = '") + TxtYear.Text + "')";
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardSupplier.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }
                        else if (CmbAccountYear.Text == "GateInwardSalesReturn")
                        {
                            String strFormula = "";
                            if (txtOption.Text != "")
                            {
                                //strFormula = ("({Tbl_GateInward.vendorType = Sales Return})");
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Sales Return" + "')";
                                strFormula = strFormula + " and ({Tbl_GateInward.InwardNo}='" + txtOption.Text + "')";
                            }
                            else
                            {
                                strFormula = ("({Tbl_GateInward.vendortype} = '") + "Sales Return" + "')";
                            }
                            FrmRptView frmreport1 = new FrmRptView("Reports\\GateInwardCustomer.rpt", strFormula, "Bt", "", "", 0, "");
                            frmreport1.Show();
                            return;
                        }

                    }
                    else if (CmbAccountYear.Text == "")
                    {
                        MessageBox.Show("Please Select any one Type ", CompanyName);
                        return;
                    }

                }

                //else if (MdlAuto.StrReportVar == "SalaryTransferBank")
                //{
                //    String strFormula = "";
                //    if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text != "")
                //    {
                //        strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                //        strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                //        strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}='" + txtOption.Text + "')";
                //    }
                //    else if (CmbMonth.Text != "" && TxtYear.Text != "" && txtOption.Text == "")
                //    {
                //        strFormula = ("({Tbl_SalaryProcess.PMonth} = '") + CmbMonth.Text + "')";
                //        strFormula = strFormula + " and ({Tbl_SalaryProcess.PYear}=" + TxtYear.Text + ")";
                //        strFormula = strFormula + " and ({Tbl_EmployeeMaster.BankName}<>'')";
                //    }
                //    FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                //    frmreport1.Show();
                //    return;
                //}

                else if (MdlAuto.StrReportVar == "EmpCTC")
                {
                    DataTable DtEmpCTC = new DataTable();
                    DtEmpCTC = BL.EmployeeCTC("EmployeeBased", txtOption.Text);
                }

                if (MdlAuto.StrReportVar == "EmpJoinDet")
                {
                    String strFormula = "";
                    if (CmbMonth.Text != "" && TxtYear.Text != "")
                    {
                        strFormula = ("({ViwEmpMonth.MonthOfJoin} = '") + CmbMonth.Text + "')";
                        strFormula = strFormula + " and ({ViwEmpMonth.YearOfJoin}='" + TxtYear.Text + "')";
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

                if (MdlAuto.StrReportVar == "EmpBirthDet")
                {
                    String strFormula = "";
                    if (CmbMonth.Text != "")
                    {
                        strFormula = ("({ViwBirthMonth.BirthMonth} = '") + CmbMonth.Text + "')";

                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }

                    else if (CmbMonth.Text == "")
                    {
                        MessageBox.Show("Please Select Month ", CompanyName);
                        return;
                    }

                }

                if (MdlAuto.StrReportVar == "LeaveCal")
                {
                    String strFormula = "";
                    if (CmbMonth.Text != "" && TxtYear.Text != "")
                    {
                        strFormula = ("({viwLeaveCalendarRPt.LeaveMonth} = '") + CmbMonth.Text + "')";
                        strFormula = strFormula + " and ({viwLeaveCalendarRPt.LeaveCalanderYear}=" + TxtYear.Text + ")";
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
                if (MdlAuto.StrReportVar == "MobileDet")
                {
                    String strFormula = "";
                    if (txtOption.Text != "" && txtBased.Text == "" && TxtBase2.Text == "")
                    {
                        strFormula = ("({Tbl_MobileDetails.DepartmentCode} = '") + txtOption.Text + "')";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (txtOption.Text == "" && txtBased.Text != "" && TxtBase2.Text == "")
                    {
                        strFormula = ("({Tbl_MobileDetails.MobileNo} = '") + txtBased.Text + "')";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (txtOption.Text == "" && txtBased.Text != "" && TxtBase2.Text == "")
                    {
                        strFormula = ("({Tbl_MobileDetails.EmployeeCode} = '") + TxtBase2.Text + "')";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (txtOption.Text != "" && txtBased.Text != "" && TxtBase2.Text == "")
                    {
                        strFormula = ("({Tbl_MobileDetails.DepartmentCode} = '") + txtOption.Text + "')";
                        strFormula = strFormula + " and ({Tbl_MobileDetails.MobileNo}='" + txtBased.Text + "')";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (txtOption.Text != "" && txtBased.Text == "" && TxtBase2.Text != "")
                    {
                        strFormula = ("({Tbl_MobileDetails.DepartmentCode} = '") + txtOption.Text + "')";
                        strFormula = strFormula + " and ({Tbl_MobileDetails.EmployeeCode}='" + TxtBase2.Text + "')";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (txtOption.Text == "" && txtBased.Text != "" && TxtBase2.Text != "")
                    {
                        strFormula = ("({Tbl_MobileDetails.MobileNo} = '") + txtBased.Text + "')";
                        strFormula = strFormula + " and ({Tbl_MobileDetails.EmployeeCode}='" + TxtBase2.Text + "')";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (txtOption.Text != "" && txtBased.Text != "" && TxtBase2.Text != "")
                    {
                        strFormula = ("({Tbl_MobileDetails.DepartmentCode} = '") + txtOption.Text + "')";
                        strFormula = strFormula + " and ({Tbl_MobileDetails.MobileNo}='" + txtBased.Text + "')";
                        strFormula = strFormula + " and ({Tbl_MobileDetails.EmployeeCode}='" + TxtBase2.Text + "')";
                        FrmRptView frmreport1 = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                        frmreport1.Show();
                        return;
                    }
                    if (txtOption.Text == "" && txtBased.Text == "" && TxtBase2.Text == "")
                    {
                        FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, "", "Bt", "", "", 0, "");
                        frmrep.Show();
                        return;
                    }
                }


                #endregion
                if (MdlAuto.StrReportVar == "InvoiceRet")
                {
                    if (CmbAccountYear.SelectedIndex != -1)
                    {
                        ReportName = SW.SWGet_Name("PrintReportName", "Tbl_InvoiceSettingScreen", "InvoiceType", CmbAccountYear.Text);

                        
                            if (OptAll.Checked == true)
                            {
                                String strFormula = "";
                                //  strFormula = ("({InvoiceDetails.InvoiceType} = '") + CmbAccountYear.Text + "')";
                                MdlAuto.StrRptName = "Reports//"+ReportName+".rpt";
                                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                frmrep.Show();
                                return;
                            }
                            else if (OptParticular.Checked == true)
                            {
                                String strFormula = "";
                                if (txtOption.Text == "" && txtBased.Text == "")
                                {
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                                if (txtOption.Text == "" && txtBased.Text != "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.LocationCode} = '") + txtOption.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                                if (txtOption.Text != "" && txtBased.Text == "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.InvoiceNo} = '") + txtBased.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                                if (txtOption.Text != "" && txtBased.Text != "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.LocationCode} = '") + txtOption.Text + "')";
                                    strFormula = strFormula + " and ({Tbl_InvoiceHd1.InvoiceNo}='" + txtBased.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                            }
                            else if (OptBetweenDates.Checked == true)
                            {
                                String strFormula = "";
                                if (txtOption.Text == "" && txtBased.Text == "")
                                {
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                                if (txtOption.Text == "" && txtBased.Text != "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.LocationCode} = '") + txtOption.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                                if (txtOption.Text != "" && txtBased.Text == "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.InvoiceNo} = '") + txtBased.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }
                                if (txtOption.Text != "" && txtBased.Text != "")
                                {
                                    strFormula = ("({Tbl_InvoiceHd1.LocationCode} = '") + txtOption.Text + "')";
                                    strFormula = strFormula + " and ({Tbl_InvoiceHd1.InvoiceNo}='" + txtBased.Text + "')";
                                    MdlAuto.StrRptName = "Reports//" + ReportName + ".rpt";
                                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "all", "", "", 0, "");
                                    frmrep.Show();
                                    return;
                                }

                            }
                        }
                    
                    MdlAuto.StrRptName = "Reports//InvoiceNew4.rpt";
                }
                if (ValidateThis())
                {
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
                OptBetweenDates.Visible = false;
                OptAll.Visible = true;
                LblAccountYear.Visible = false;
                CmbAccountYear.Visible = false;
                ChkInvoice.Visible = false;
                groupBox3.Visible = false;
                checkBox1.Visible = false;

                if (MdlAuto.intOptBet == 1)
                {
                    OptBetweenDates.Visible = true;
                    checkBox1.Visible = false;
                }
                if (MdlAuto.intOptBet == 1)
                {
                    if (MdlAuto.StrReportVar != "WeeklySplit")
                        OptBetweenDates.Visible = true;

                }
                else
                {
                    OptBetweenDates.Visible = false;
                    checkBox1.Visible = false;
                }

                

                if (MdlAuto.StrReportVar == "InvoiceRet")
                {
                    CmbAccountYear.Visible = true;
                    LblAccountYear.Visible = true;
                    ChkInvoice.Visible = false;
                    CmbAccountYear.SelectedIndex = -1;


                    lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                   
                   
                   
                }
                if (MdlAuto.StrReportVar == "AnnI")
                {
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    OptBetweenDates.Checked = true;
                    checkBox1.Visible = false;
                    lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                }
                else if (MdlAuto.StrReportVar == "AnnII")
                {
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    OptBetweenDates.Checked = true;
                    checkBox1.Visible = false;

                    lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                }
                else if (MdlAuto.StrReportVar == "WeeklySplit")
                {

                    LblFrom.Visible = true;
                    LblFrom.Text = "From Month :";
                    CmbMonth.Visible = true;
                    lbltmnth.Visible = true;
                    lbltmnth.Text = "To Month         :";
                    cmbBxToMnth.Visible = true;
                    LblTo.Visible = true;
                    LblTo.Text = "From Year  :";
                    cmbBxfy.Visible = true;
                    lbltyear.Visible = true;
                    lbltyear.Text = "To Year        :";
                    cmbBxty.Visible = true;
                    ChkCumulative.Visible = true;
                    ChkCumulative.Text = "Weekly";
                    ChkCumulative.Checked = false;

                    //lblBase.Visible = true;
                    //lblBase.Text = "Employee Code";
                    // txtBased.Visible = true;
                    //txtBased.Text = "";

                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    OptBetweenDates.Visible = false;
                    btnChequePrint.Visible = false;

                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand(
                        "SELECT DISTINCT YEAR(OTDate) AS YearNo " +
                        "FROM OTCalculationHD " +
                        "WHERE OTDate IS NOT NULL " +
                        "ORDER BY YearNo", con);
                    SqlDataReader drYear = cmd.ExecuteReader();

                    cmbBxfy.Items.Clear();
                    cmbBxty.Items.Clear();

                    while (drYear.Read())
                    {
                        cmbBxfy.Items.Add(drYear["YearNo"].ToString());
                        cmbBxty.Items.Add(drYear["YearNo"].ToString());
                    }

                    drYear.Close();
                    con.Close();

                    cmbBxfy.SelectedIndex = -1;
                    cmbBxty.SelectedIndex = -1;
                    AlignWeeklySplitControls();


                    return;
                }
                else if (MdlAuto.StrReportVar == "WeeklySplitSummary")
                {

                    LblFrom.Visible = true;
                    LblFrom.Text = "From Month :";
                    CmbMonth.Visible = true;
                    lbltmnth.Visible = true;
                    lbltmnth.Text = "To Month         :";
                    cmbBxToMnth.Visible = true;
                    LblTo.Visible = true;
                    LblTo.Text = "From Year  :";
                    cmbBxfy.Visible = true;
                    lbltyear.Visible = true;
                    lbltyear.Text = "To Year        :";
                    cmbBxty.Visible = true;
                    ChkCumulative.Visible = false;
                   // ChkCumulative.Text = "Weekly";
                    ChkCumulative.Checked = false;
                   // checkBox1.Visible = false;
                    //lblBase.Visible = true;
                    //lblBase.Text = "Employee Code";
                    // txtBased.Visible = true;
                    //txtBased.Text = "";

                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    OptBetweenDates.Visible = false;
                    btnChequePrint.Visible = false;

                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand(
                        "SELECT DISTINCT YEAR(OTDate) AS YearNo " +
                        "FROM OTCalculationHD " +
                        "WHERE OTDate IS NOT NULL " +
                        "ORDER BY YearNo", con);
                    SqlDataReader drYear = cmd.ExecuteReader();

                    cmbBxfy.Items.Clear();
                    cmbBxty.Items.Clear();

                    while (drYear.Read())
                    {
                        cmbBxfy.Items.Add(drYear["YearNo"].ToString());
                        cmbBxty.Items.Add(drYear["YearNo"].ToString());
                    }

                    drYear.Close();
                    con.Close();

                    cmbBxfy.SelectedIndex = -1;
                    cmbBxty.SelectedIndex = -1;
                    AlignWeeklySplitControls();


                    return;
                }
                else if (MdlAuto.StrReportVar == "RG1")
                {
                    OptAll.Visible = true;
                    OptParticular.Visible = true;
                    OptBetweenDates.Visible = false;
                    checkBox1.Visible = false;

                    lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                }
                else if (MdlAuto.StrReportVar == "OutStandingRemainder"|| MdlAuto.StrReportVar == "OutStandingAgeing")
                {
                    OptAll.Visible = true;
                    OptParticular.Visible = true;
                   OptBetweenDates.Visible = false;
                   checkBox1.Visible = false;
                   lbltmnth.Visible = false;
                   cmbBxToMnth.Visible = false;
                   cmbBxfy.Visible = false;
                   lbltyear.Visible = false;
                   cmbBxty.Visible = false;
                }
                else if (MdlAuto.StrReportVar == "MaintainenceCheckList")
                {
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    LblAccountYear.Visible = true;
                    CmbAccountYear.Visible = true;
                    lblOption.Visible = true;
                    txtOption.Visible = true;
                    lblOption.Text = "Item Code";
                    checkBox1.Visible = false;
                    //txtBased.Visible = true;
                    lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;

                }
                else if (MdlAuto.StrReportVar == "CustomerQuotation")
                {
                    ChkCumulative.Visible = true;
                   
                    ChkCumulative.Text = "Included Techincal Document";
                    checkBox1.Visible = false;
                    lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                }
                else if (MdlAuto.StrReportVar == "Attendance" && MdlAuto.EmployeeReport == 1)
                {
                    OptBetweenDates.Checked = true;
                    txtOption.Text = MdlAuto.StrLoginEmployeeCode;
                    txtOption.Enabled = false;
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    LblRptType.Visible = true;
                    LblRptType.Text = "Report Type";
                    CmbRptType.Visible = true;
                    checkBox1.Visible = false;
                    lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                    
                }
                else if (MdlAuto.StrReportVar == "BreakDownReport" || MdlAuto.StrReportVar == "BreakDownMaintanceRpt")
                {
                    CmbAccountYear.Visible = false;
                    LblAccountYear.Visible = false;
                    OptAll.Visible = true;
                    OptParticular.Visible = true;
                    OptBetweenDates.Visible = true;
                    txtBased.Visible = false;
                    checkBox1.Visible = false;
                    lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                }
                else
                {
                    OptAll.Visible = true;
                    OptParticular.Visible = true;
                    checkBox1.Visible = false;
                    lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                    cmbBxfy.Visible = false;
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
        public void MaintainenceCheckList()
        {
            string strFormula;

            if (OptAll.Checked)
            {
                MdlAuto.StrRptName = "Reports//MaintanenceChkListDaily.rpt";
                BL.ItemLedger(txtOption.Text, "", "", "", "All");
                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, "", "all", "", "", 0, "");
                frmrep.Show();

            }
            else if ((OptParticular.Checked) && (CmbRptType.Text == "Monthly"))
            {
                MdlAuto.StrRptName = "Reports//SubConLedger.rpt";
                BL.ItemLedger(txtOption.Text, "", "", txtBased.Text, "Particular");
                strFormula = ("({Tbl_SubConLedger.ItemCode} = '") + txtOption.Text + "')";
                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                frmrep.Show();
            }


            else if ((OptBetweenDates.Checked) && ((ChkCumulative.Checked == true)))
            {
                MdlAuto.StrRptName = "Reports//SubConLedgerCum.rpt";
                DateTime stdate = Convert.ToDateTime(DTPFrom.Text);
                DateTime enddate = Convert.ToDateTime(DTPTo.Text);
                if (txtBased.Text == "")
                {
                    //strFormula = "({Tbl_ItemLedger.TransDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ItemLedger.TransDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                    strFormula = "";
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
                else
                {
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = ("({Tbl_SubConLedger.ItemCode} = '") + txtBased.Text + "')";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
            }

            else if (OptBetweenDates.Checked)
            {
                MdlAuto.StrRptName = "Reports//SubConLedger.rpt";
                DateTime stdate = Convert.ToDateTime(DTPFrom.Text);
                DateTime enddate = Convert.ToDateTime(DTPTo.Text);
                if (txtBased.Text == "")
                {
                    strFormula = "({Tbl_SubConLedger.TransDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ItemLedger.TransDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = "";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
                else
                {
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = ("({Tbl_SubConLedger.ItemCode} = '") + txtBased.Text + "')";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
            }
        }

        private void FrmReport_Activated(object sender, EventArgs e)
        {
            try
            {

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
            if (MdlAuto.StrReportVar == "MaintainenceCheckList" )
            {
                BtnPrint.Visible = true;
                OptAll.Visible = false;
                OptParticular.Visible = false;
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
                lblOption.Text = "Item Code :";
                lblOption.Visible = true;
                lblOptionF1.Visible = false;
                LblAccountYear.Visible = true;
                CmbAccountYear.Visible = true;
                CmbAccountYear.Items.Clear();
                CmbAccountYear.Items.Add("Monthly");
                CmbAccountYear.Items.Add("Weekly");
                CmbAccountYear.Items.Add("Daily");

                  lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                return;
            }
            else if (MdlAuto.StrReportVar == "WeeklySplit")
            {
                LblFrom.Visible = true;
                LblFrom.Text = "From Month  :";
                CmbMonth.Visible = true;
                lbltmnth.Visible = true;
                lbltmnth.Text = "To Month         :";
                cmbBxToMnth.Visible = true;
                LblTo.Visible = true;
                LblTo.Text = "From Year  :";
                cmbBxfy.Visible = true;
                lbltyear.Visible = true;
                lbltyear.Text = "To Year         :";
                cmbBxty.Visible = true;
                ChkCumulative.Visible = true;
                ChkCumulative.Text = "Weekly";
                ChkCumulative.Checked = false;

                // lblBase.Visible = true;
                //lblBase.Text = "Employee Code";
                //txtBased.Visible = true;
                //txtBased.Text = "";

                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Visible = false;


                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand(
                    "SELECT DISTINCT YEAR(OTDate) AS YearNo " +
                    "FROM OTCalculationHD " +
                    "WHERE OTDate IS NOT NULL " +
                    "ORDER BY YearNo", con);
                SqlDataReader drYear = cmd.ExecuteReader();

                cmbBxfy.Items.Clear();
                cmbBxty.Items.Clear();

                while (drYear.Read())
                {
                    cmbBxfy.Items.Add(drYear["YearNo"].ToString());
                    cmbBxty.Items.Add(drYear["YearNo"].ToString());
                }

                drYear.Close();
                con.Close();

                cmbBxfy.SelectedIndex = -1;
                cmbBxty.SelectedIndex = -1;

                AlignWeeklySplitControls();

                return;
            }
            else if (MdlAuto.StrReportVar == "WeeklySplitSummary")
            {
                LblFrom.Visible = true;
                LblFrom.Text = "From Month  :";
                CmbMonth.Visible = true;
                lbltmnth.Visible = true;
                lbltmnth.Text = "To Month         :";
                cmbBxToMnth.Visible = true;
                LblTo.Visible = true;
                LblTo.Text = "From Year  :";
                cmbBxfy.Visible = true;
                lbltyear.Visible = true;
                lbltyear.Text = "To Year         :";
                cmbBxty.Visible = true;
                ChkCumulative.Visible = false;
                //ChkCumulative.Text = "Weekly";
                ChkCumulative.Checked = false;

                // lblBase.Visible = true;
                //lblBase.Text = "Employee Code";
                //txtBased.Visible = true;
                //txtBased.Text = "";

                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Visible = false;


                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand(
                    "SELECT DISTINCT YEAR(OTDate) AS YearNo " +
                    "FROM OTCalculationHD " +
                    "WHERE OTDate IS NOT NULL " +
                    "ORDER BY YearNo", con);
                SqlDataReader drYear = cmd.ExecuteReader();

                cmbBxfy.Items.Clear();
                cmbBxty.Items.Clear();

                while (drYear.Read())
                {
                    cmbBxfy.Items.Add(drYear["YearNo"].ToString());
                    cmbBxty.Items.Add(drYear["YearNo"].ToString());
                }

                drYear.Close();
                con.Close();

                cmbBxfy.SelectedIndex = -1;
                cmbBxty.SelectedIndex = -1;

                AlignWeeklySplitControls();

                return;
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
            LblFrom.Text = "From";
            LblTo.Text = "To";
            CmbMonth.Visible = false;
            TxtYear.Visible = false; 
            GrpBRS.Visible = false;
           
            OptAll.Visible = true;

            CmbRptType.Visible = false;
            LblRptType.Visible = false;




            if (MdlAuto.intOptBet == 1)
            {
                if (MdlAuto.StrReportVar != "WeeklySplit")
                    OptBetweenDates.Visible = true;
            }
            else
            {
                OptBetweenDates.Visible = false;
            }
            lblOption.Text = MdlAuto.StrKeyFldDescription;
            lblBase.Text = MdlAuto.strBaseDescription;
            this.Text = MdlAuto.Strtitle;


            if (MdlAuto.StrReportVar == "Attendance" && MdlAuto.EmployeeReport == 0)
            {
                //OptBetweenDates.Checked = true;
                OptBetweenDates.Visible = true;
                lblOptionF1.Visible = false;
                OptAll.Visible = true;
                OptParticular.Visible = true;
                Grp.Visible = false;
                LblRptType.Visible = true;
                LblRptType.Text = "Report Type";
                //lblOption.Visible = true;
                //txtOption.Visible = true;
                //CmbMonth.Visible = true;
                // TxtYear.Visible = true;
                //LblFrom.Visible = true;
                //CmbMonth.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("MMM");
                //TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                //LblTo.Visible = true;
                //txtdtfrom.Visible = true;
                //txtdtto.Visible = true;
                CmbRptType.Visible = true;
                //DTPFrom.Visible = true;
                //DTPTo.Visible = true;



                lbltmnth.Visible = false;
                cmbBxToMnth.Visible = false;
                cmbBxfy.Visible = false;
                lbltyear.Visible = false;
                cmbBxty.Visible = false;
            }


         

            if (MdlAuto.StrReportVar == "AnnI")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Checked = true;

                 lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
            }
            else if (MdlAuto.StrReportVar == "EmpCTC")
            {
                OptAll.Visible = false;
                OptParticular.Visible = true;
                OptParticular.Checked = true;
                OptBetweenDates.Visible = false;

               lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
            }
            else if (MdlAuto.StrReportVar == "ItemSpec")
            {
                OptAll.Visible = false;
                OptParticular.Visible = true;
                OptParticular.Checked = true;
                OptBetweenDates.Visible = false;

                lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
            }
            else if (MdlAuto.StrReportVar == "AnnII")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Checked = true;

                 lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
            }
            else if (MdlAuto.StrReportVar == "OutStandingRemainder"|| MdlAuto.StrReportVar == "OutStandingAgeing")
            {
                OptAll.Visible = true;
                OptParticular.Visible = true;
                OptBetweenDates.Visible = false;

                  lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
            }
            else if (MdlAuto.StrReportVar == "WeeklySplit")
            {
                {
                    LblFrom.Visible = true;
                    LblFrom.Text = "From Month  :";
                    CmbMonth.Visible = true;
                    lbltmnth.Visible = true;
                    lbltmnth.Text = "To Month       :";
                    cmbBxToMnth.Visible = true;
                    LblTo.Visible = true;
                    LblTo.Text = "From Year   :";
                    cmbBxfy.Visible = true;
                    lbltyear.Visible = true;
                    lbltyear.Text = "To Year        :";
                    cmbBxty.Visible = true;
                    ChkCumulative.Visible = true;
                    ChkCumulative.Text = "Weekly";
                    ChkCumulative.Checked = false;

                    //lblBase.Visible = true;
                    //lblBase.Text = "Employee Code";
                    //txtBased.Visible = true;
                    //txtBased.Text = "";

                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    OptBetweenDates.Visible = false;


                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand(
                        "SELECT DISTINCT YEAR(OTDate) AS YearNo " +
                        "FROM OTCalculationHD " +
                        "WHERE OTDate IS NOT NULL " +
                        "ORDER BY YearNo", con);
                    SqlDataReader drYear = cmd.ExecuteReader();

                    cmbBxfy.Items.Clear();
                    cmbBxty.Items.Clear();

                    while (drYear.Read())
                    {
                        cmbBxfy.Items.Add(drYear["YearNo"].ToString());
                        cmbBxty.Items.Add(drYear["YearNo"].ToString());
                    }

                    drYear.Close();
                    con.Close();

                    cmbBxfy.SelectedIndex = -1;
                    cmbBxty.SelectedIndex = -1;
                    AlignWeeklySplitControls();

                    return;
                }
            }
            else if (MdlAuto.StrReportVar == "WeeklySplitSummary")
            {
                {
                    LblFrom.Visible = true;
                    LblFrom.Text = "From Month  :";
                    CmbMonth.Visible = true;
                    lbltmnth.Visible = true;
                    lbltmnth.Text = "To Month       :";
                    cmbBxToMnth.Visible = true;
                    LblTo.Visible = true;
                    LblTo.Text = "From Year   :";
                    cmbBxfy.Visible = true;
                    lbltyear.Visible = true;
                    lbltyear.Text = "To Year        :";
                    cmbBxty.Visible = true;
                    ChkCumulative.Visible = false;
                   // ChkCumulative.Text = "Weekly";
                    ChkCumulative.Checked = false;

                    //lblBase.Visible = true;
                    //lblBase.Text = "Employee Code";
                    //txtBased.Visible = true;
                    //txtBased.Text = "";

                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    OptBetweenDates.Visible = false;


                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand(
                        "SELECT DISTINCT YEAR(OTDate) AS YearNo " +
                        "FROM OTCalculationHD " +
                        "WHERE OTDate IS NOT NULL " +
                        "ORDER BY YearNo", con);
                    SqlDataReader drYear = cmd.ExecuteReader();

                    cmbBxfy.Items.Clear();
                    cmbBxty.Items.Clear();

                    while (drYear.Read())
                    {
                        cmbBxfy.Items.Add(drYear["YearNo"].ToString());
                        cmbBxty.Items.Add(drYear["YearNo"].ToString());
                    }

                    drYear.Close();
                    con.Close();

                    cmbBxfy.SelectedIndex = -1;
                    cmbBxty.SelectedIndex = -1;
                    AlignWeeklySplitControls();

                    return;
                }
            }  
            else if (MdlAuto.StrReportVar == "RG1")
            {
                OptAll.Visible = true;
                OptParticular.Visible = true;
                OptBetweenDates.Visible = false;

                lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
            }
            else if (MdlAuto.StrReportVar == "Attendance" && MdlAuto.EmployeeReport == 1)
            {
                OptBetweenDates.Checked = true;
                txtOption.Text = MdlAuto.StrLoginEmployeeCode;
                txtOption.Enabled = false;
                OptAll.Visible = false;
                OptParticular.Visible = false;
                LblRptType.Visible = true;
                LblRptType.Text = "Report Type";
                CmbRptType.Visible = true;

                 lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
            }
            else if (MdlAuto.StrReportVar == "SalaryTransferBank" || MdlAuto.StrReportVar == "VPPPayable" || MdlAuto.StrReportVar == "LTAProcess" || MdlAuto.StrReportVar == "MedicalProcess")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                CmbMonth.SelectedIndex = -1;
                TxtYear.Text = "";
                txtOption.Clear();
                OptBetweenDates.Visible = false;
                txtdtfrom.Visible = false;
                txtdtto.Visible = false;
                DTPFrom.Visible = false;
                DTPTo.Visible = false;
                OptAll.Checked = false;
                txtOption.Visible = false;
                lblOption.Visible = false;
                lblOptionF1.Visible = false;
                LblAccountYear.Visible = true;
                CmbAccountYear.Visible = true;
                CmbAccountYear.SelectedIndex = -1;

                 lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                //CmbAccountYear.Items.Clear();
                //CmbAccountYear.Items.Add("SalaryTransferBank");
                //CmbAccountYear.Items.Add("VPPPayable");
                //CmbAccountYear.Items.Add("LTAProcess");
                //CmbAccountYear.Items.Add("MedicalProcess");
                return;
            }
            else if (MdlAuto.StrReportVar == "GateInwardSupplier" || MdlAuto.StrReportVar == "GateInwardCustomer" || MdlAuto.StrReportVar == "GateInwardRetGRN" || MdlAuto.StrReportVar == "GateInwardSubContractor" || MdlAuto.StrReportVar == "GateInwardBoth" || MdlAuto.StrReportVar == "GateInwardSalesReturn")
            {
                BtnPrint.Visible = true;
                OptAll.Visible = false;
                OptParticular.Visible = false;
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
                lblOption.Text = "Gate Inward No :";
                lblOption.Visible = true;
                lblOptionF1.Visible = false;
                LblAccountYear.Visible = true;
                CmbAccountYear.Visible = true;
                CmbAccountYear.Items.Clear();
                CmbAccountYear.Items.Add("GateInwardSupplier");
                CmbAccountYear.Items.Add("GateInwardCustomer");
                CmbAccountYear.Items.Add("GateInwardRetGRN");
                CmbAccountYear.Items.Add("GateInwardSubContractor");
                CmbAccountYear.Items.Add("GateInwardBoth");
                CmbAccountYear.Items.Add("GateInwardSalesReturn");

                lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                return;
            }

            //else if (MdlAuto.StrReportVar == "SalaryTransferBank")
            //{
            //    OptAll.Visible = false;
            //    OptParticular.Visible = false;
            //    CmbMonth.SelectedIndex = -1;
            //    TxtYear.Text = "";
            //    txtOption.Clear();
            //    OptBetweenDates.Visible = false;
            //    txtdtfrom.Visible = false;
            //    txtdtto.Visible = false;
            //    DTPFrom.Visible = false;
            //    DTPTo.Visible = false;
            //    OptAll.Checked = false;
            //    txtOption.Visible = false;
            //    lblOption.Visible = false;
            //    lblOptionF1.Visible = false;
            //    LblFrom.Text = "Month";
            //    LblTo.Text = "Year";
            //    LblFrom.Visible = true;
            //    LblTo.Visible = true;
            //    CmbMonth.Visible = true;
            //    TxtYear.Visible = true;
            //    TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
            //    CmbMonth.Focus();
            //    return;
            //}
            else if (MdlAuto.StrReportVar == "EmpJoinDet")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                CmbMonth.SelectedIndex = -1;
                TxtYear.Text = "";
                txtOption.Clear();
                OptBetweenDates.Visible = false;
                txtdtfrom.Visible = false;
                txtdtto.Visible = false;
                DTPFrom.Visible = false;
                DTPTo.Visible = false;
                OptAll.Checked = false;
                txtOption.Visible = false;
                lblOption.Visible = false;
                lblOptionF1.Visible = false;
                LblFrom.Text = "Month";
                LblTo.Text = "Year";
                LblFrom.Visible = true;
                LblTo.Visible = true;
                CmbMonth.Visible = true;
                TxtYear.Visible = true;
                TxtYear.ReadOnly = false;
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                CmbMonth.Focus();

                lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                return;
            }
            else if (MdlAuto.StrReportVar == "EmpOTWekDet")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                CmbMonth.SelectedIndex = -1;
                TxtYear.Text = "";
                txtOption.Clear();
                OptBetweenDates.Visible = false;
                txtdtfrom.Visible = false;
                txtdtto.Visible = false;
                DTPFrom.Visible = false;
                DTPTo.Visible = false;
                OptAll.Checked = false;
                txtOption.Visible = false;
                lblOption.Visible = false;
                lblOptionF1.Visible = false;
                LblFrom.Text = "Month";
                LblTo.Text = "Year";
                LblFrom.Visible = true;
                LblTo.Visible = true;
                CmbMonth.Visible = true;
                TxtYear.Visible = true;
                TxtYear.ReadOnly = false;
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                CmbMonth.Focus();

                 lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                return;
            }

            else if (MdlAuto.StrReportVar == "EmpBirthDet")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                CmbMonth.SelectedIndex = -1;
                TxtYear.Text = "";
                txtOption.Clear();
                OptBetweenDates.Visible = false;
                txtdtfrom.Visible = false;
                txtdtto.Visible = false;
                DTPFrom.Visible = false;
                DTPTo.Visible = false;
                OptAll.Checked = false;
                txtOption.Visible = false;
                lblOption.Visible = false;
                lblOptionF1.Visible = false;
                LblFrom.Text = "Month";
                LblTo.Text = "Year";
                LblFrom.Visible = true;
                LblTo.Visible = false;
                CmbMonth.Visible = true;
                TxtYear.Visible = false;

                 lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                CmbMonth.Focus();
                return;
            }


            else if (MdlAuto.StrReportVar == "LeaveCal")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                CmbMonth.SelectedIndex = -1;
                TxtYear.Text = "";
                txtOption.Clear();
                OptBetweenDates.Visible = false;
                txtdtfrom.Visible = false;
                txtdtto.Visible = false;
                DTPFrom.Visible = false;
                DTPTo.Visible = false;
                OptAll.Checked = false;
                txtOption.Visible = false;
                lblOption.Visible = false;
                lblOptionF1.Visible = false;
                LblFrom.Text = "Month";
                LblTo.Text = "Year";
                LblFrom.Visible = true;
                LblTo.Visible = true;
                CmbMonth.Visible = true;
                TxtYear.Visible = true;
                TxtYear.ReadOnly = false;

                lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                CmbMonth.Focus();
                return;
            }

            else if (MdlAuto.StrReportVar == "MobileDet")
            {
                if (ChkCumulative.Checked == true)
                {
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    OptBetweenDates.Visible = false;
                    lblOption.Visible = false;
                    lblOptionF1.Visible = false;
                    lblBase.Visible = false;
                    LblBase2.Visible = false;
                    txtOption.Visible = false;
                    TxtBase2.Visible = true;
                    txtBased.Visible = true;
                    LblBase2.Text = "Employee Code";
                    ChkCumulative.Visible = true;
                    ChkCumulative.Text = "Mobile History";

                     lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                    return;
                }
                else
                {
                    OptAll.Visible = false;
                    OptParticular.Visible = false;
                    OptBetweenDates.Visible = false;
                    lblOption.Visible = true;
                    lblOptionF1.Visible = true;
                    lblBase.Visible = true;
                    LblBase2.Visible = true;
                    txtOption.Visible = true;
                    TxtBase2.Visible = true;
                    txtBased.Visible = true;
                    LblBase2.Text = "Employee Code";
                    ChkCumulative.Visible = true;
                    ChkCumulative.Text = "Mobile History";

                    lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                    return;
                }
            }
            else
            {
                OptAll.Visible = true;
                OptParticular.Visible = true;
            }


            if (MdlAuto.StrReportVar == "ItemLedger" || MdlAuto.StrReportVar == "PartLedger" || MdlAuto.StrReportVar == "SubConLedger")
            {
                ChkCumulative.Visible = true;
                OptParticular.Visible = false;
                OptAll.Visible = false;
                OptBetweenDates.Visible = true;
                OptBetweenDates.Checked = true;

                 lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
            }

            else if (MdlAuto.StrReportVar == "Inspection")
            {
                
                    OptAll.Visible = true;
                    OptParticular.Visible = true;
                    OptBetweenDates.Visible = true;

                     lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                   
                    return;
                
            }

            else if (MdlAuto.StrReportVar == "SCInspection")
            {

                OptAll.Visible = true;
                OptParticular.Visible = true;
                OptBetweenDates.Visible = true;

                 lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                return;

            }

            else if (MdlAuto.StrReportVar == "FinalInspection")
            {
                OptAll.Visible = true;
                OptParticular.Visible = true;
                OptBetweenDates.Visible = true;

                lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                return;
            }
            else if (MdlAuto.StrReportVar == "OTWagesReport")
            {
                OptAll.Visible = false;
                OptParticular.Visible = false;
                OptBetweenDates.Visible = true;
                OptBetweenDates.Checked = true;
                txtOption.Visible = true;
                lblOption.Visible = true;
                lblOption.Text = "Location Code";
                txtBased.Visible = false;
                lblBase.Visible = false;
                txtdtfrom.Visible = true;
                txtdtto.Visible = true;
                LblFrom.Visible = true;
                LblTo.Visible = true;
                LblFrom.Text = "Week Start";
                LblTo.Text = "Week End";
                txtOption.Clear();

                 lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                return;
            }

            else if (MdlAuto.StrReportVar == "PredisInspection")
            {
                OptAll.Visible = true;
                OptParticular.Visible = true;
                OptBetweenDates.Visible = true;

                lbltmnth.Visible = false;
                    cmbBxToMnth.Visible = false;
                    cmbBxfy.Visible = false;
                    lbltyear.Visible = false;
                    cmbBxty.Visible = false;
                return;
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
            sql = "select distinct particulars,accounttype,amount,AccYear,acccode from Tbl_TrailBalance where acccode in (select Acccode from Tbl_Account where FallsUnder='Direct Expenses' or FallsUnder='Direct Incomes' or FallsUnder='Indirect Incomes' or FallsUnder='Trading Income' or FallsUnder='Indirect Expenses' or FallsUnder='Trading Expenses') group by acccode,accounttype,particulars,amount,AccYear";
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
                    sql = "Select distinct FallsUnder,AccName,AccCode from Tbl_Account where AccName ='" + AccName + "' and Accyear='" + (AccYr) + "'";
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

                    if ((SchCategory == "Fixed Liabilities") || (SchCategory == "Current Liabilities") || (SchCategory == "Direct Incomes") || (SchCategory == "Indirect Incomes") || (SchCategory == "Trading Income") || (SchCategory == "Investments")||(SchCategory=="Capital Account")||(SchCategory=="Loans (Liability)")||(SchCategory=="Branch/Divisions")||(SchCategory=="Suspense A/C")||(SchCategory=="Sales Accounts"))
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
                    else if ((SchCategory == "Fixed Assets") || (SchCategory == "Current Assets") || (SchCategory == "Direct Expenses") || (SchCategory == "Indirect Expenses") || (SchCategory == "Trading Expenses")||(SchCategory=="Purchase Accounts")||(SchCategory=="Misc.Expenses(ASSET)"))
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

                    //if (AccCode == "A00217")
                    //{
                    //    MessageBox.Show("AA");
                    //}
                    //string a="aa cc"
                    //    a.to

                    if ((SchCategory == "Fixed Liabilities") || (SchCategory == "Current Liabilities") || (SchCategory == "Direct Incomes") || (SchCategory == "Indirect Incomes") || (SchCategory == "Trading Income") || (SchCategory == "Investments"))
                    //if (SchCategory == "CURRENT LIABILITIES" || SchCategory == "FIXED LIABILITIES" || SchCategory == "DIRECT INCOMES" || SchCategory == "INDIRECT INCOMES" || SchCategory == "TRADING INCOME")
                    {
                        Callincome();
                        SelectDtData2 = BL.SelectCallInsert("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Math.Round(Total,2)));
                    }
                    else if ((SchCategory == "Fixed Assets") || (SchCategory == "Current Assets") || (SchCategory == "Direct Expenses") || (SchCategory == "Indirect Expenses") || (SchCategory == "Trading Expenses"))
                    //if (SchCategory == "CURRENT ASSETS" || SchCategory == "FIXED ASSETS" || SchCategory == "DIRECT EXPENSES" || SchCategory == "INDIRECT EXPENSES" || SchCategory == "TRADING EXPENSES")
                    {

                        CallcashBank();
                        SelectDtData2 = BL.SelectCallInsert("InsertCash", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Math.Round(Total,2)));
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
                        Total = temp - temp1 + temp2;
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
                    FrmView FrmV = new FrmView(this, "RepNew");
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
                FrmView FrmV = new FrmView(this, "RepNew");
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
                    FrmView FrmV = new FrmView(this, "RepNew");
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
                if (MdlAuto.StrReportVar == "MobileDet")
                {
                    if (ChkCumulative.Checked == true)
                    {
                        OptAll.Visible = false;
                        OptParticular.Visible = false;
                        OptBetweenDates.Visible = false;
                        lblOption.Visible = false;
                        lblOptionF1.Visible = false;
                        lblBase.Visible = true;
                        LblBase2.Visible = false;
                        txtOption.Visible = false;
                        TxtBase2.Visible = false;
                        txtBased.Visible = true;
                        LblBase2.Text = "Employee Code";
                        ChkCumulative.Visible = true;
                        ChkCumulative.Text = "Mobile History";
                        return;
                    }
                    else
                    {
                        OptAll.Visible = false;
                        OptParticular.Visible = false;
                        OptBetweenDates.Visible = false;
                        lblOption.Visible = true;
                        lblOptionF1.Visible = true;
                        lblBase.Visible = true;
                        LblBase2.Visible = true;
                        txtOption.Visible = true;
                        TxtBase2.Visible = true;
                        txtBased.Visible = true;
                        LblBase2.Text = "Employee Code";
                        ChkCumulative.Visible = true;
                        ChkCumulative.Text = "Mobile History";
                        return;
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
        private void AlignWeeklySplitControls()
        {
            int leftLabel = 50;
            int leftControl = 150;

            int rightLabel = 350;
            int rightControl = 450;

            int topStart = 55;
            int gap = 48;


            LblFrom.SetBounds(leftLabel, topStart, 120, 20);
            CmbMonth.SetBounds(leftControl, topStart, 130, 20);

            LblTo.SetBounds(rightLabel, topStart, 120, 20);
            cmbBxfy.SetBounds(rightControl, topStart, 140, 25);


            lbltmnth.SetBounds(leftLabel, topStart + gap, 120, 20);
            cmbBxToMnth.SetBounds(leftControl, topStart + gap, 140, 20);

            lbltyear.SetBounds(rightLabel, topStart + gap, 120, 20);
            cmbBxty.SetBounds(rightControl, topStart + gap, 140, 25);


            ChkCumulative.SetBounds(rightControl + 160, topStart, 120, 25);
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
            StrRptDest = "ChequePrint";
             if (ValidateThis())
             {
                
                 
                                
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

                    if ((SchCategory == "Fixed Liabilities") || (SchCategory == "Current Liabilities") || (SchCategory == "Direct Incomes") || (SchCategory == "Indirect Incomes") || (SchCategory == "Trading Income") || (SchCategory == "Investments"))
                    //if (SchCategory == "CURRENT LIABILITIES" || SchCategory == "FIXED LIABILITIES" || SchCategory == "DIRECT INCOMES" || SchCategory == "INDIRECT INCOMES" || SchCategory == "TRADING INCOME")
                    {
                        //Callincome();
                        //SelectDtData2 = BL.SelectCallInsert("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(Total));
                        CallincomePrevious();
                        SelectDtData2 = BL.SelectCallInsertPrevious("InsertIncome", AccCode, AccName, MdlAuto.StrAccYear, accmode, Convert.ToString(CTotal), Convert.ToString(Total));
                    }
                    else if ((SchCategory == "Fixed Assets") || (SchCategory == "Current Assets") || (SchCategory == "Direct Expenses") || (SchCategory == "Indirect Expenses") || (SchCategory == "Trading Expenses"))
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

        private void txtOption_TextChanged(object sender, EventArgs e)
        {

        }



        private void ItemLedger()
        {
            string strFormula;
            if (OptAll.Checked)
            {
                MdlAuto.StrRptName = "Reports//ItemLedger.rpt";
                BL.ItemLedger(txtOption.Text, "", "", "", "All");
                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, "", "all", "", "", 0, "");
                frmrep.Show();

            }
            else if (OptParticular.Checked)
            {
                MdlAuto.StrRptName = "Reports//ItemLedger.rpt";
                BL.ItemLedger(txtOption.Text, "", "", txtBased.Text, "Particular");
                strFormula = ("({Tbl_ItemLedger.ItemCode} = '") + txtOption.Text + "')";
                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                frmrep.Show();
            }


            else if ((OptBetweenDates.Checked) && ((ChkCumulative.Checked == true)))
            {
                MdlAuto.StrRptName = "Reports//ItemLedgerCum.rpt";
                DateTime stdate = Convert.ToDateTime(DTPFrom.Text);
                DateTime enddate = Convert.ToDateTime(DTPTo.Text);
                if (txtBased.Text == "")
                {
                    //strFormula = "({Tbl_ItemLedger.TransDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ItemLedger.TransDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                    strFormula = "";
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
                else
                {
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = ("({Tbl_ItemLedger.ItemCode} = '") + txtBased.Text + "')";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
            }

            else if (OptBetweenDates.Checked)
            {
                MdlAuto.StrRptName = "Reports//ItemLedger.rpt";
                DateTime stdate = Convert.ToDateTime(DTPFrom.Text);
                DateTime enddate = Convert.ToDateTime(DTPTo.Text);
                if (txtBased.Text == "")
                {
                    strFormula = "({Tbl_ItemLedger.TransDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ItemLedger.TransDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = "";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
                else
                {
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = ("({Tbl_ItemLedger.ItemCode} = '") + txtBased.Text + "')";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
            }

        }



        private void PartLedger()
        {
            string strFormula;
            if (OptAll.Checked)
            {
                MdlAuto.StrRptName = "Reports//PartLedger.rpt";
                BL.ItemLedger(txtOption.Text, "", "", "", "All");
                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, "", "all", "", "", 0, "");
                frmrep.Show();

            }
            else if (OptParticular.Checked)
            {
                MdlAuto.StrRptName = "Reports//PartLedger.rpt";
                BL.ItemLedger(txtOption.Text, "", "", txtBased.Text, "Particular");
                strFormula = ("({Tbl_PartLedger.ItemCode} = '") + txtOption.Text + "')";
                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                frmrep.Show();
            }


            else if ((OptBetweenDates.Checked) && ((ChkCumulative.Checked == true)))
            {
                MdlAuto.StrRptName = "Reports//PartedgerCum.rpt";
                DateTime stdate = Convert.ToDateTime(DTPFrom.Text);
                DateTime enddate = Convert.ToDateTime(DTPTo.Text);
                if (txtBased.Text == "")
                {
                    //strFormula = "({Tbl_ItemLedger.TransDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ItemLedger.TransDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                    strFormula = "";
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
                else
                {
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = ("({Tbl_PartLedger.ItemCode} = '") + txtBased.Text + "')";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
            }

            else if (OptBetweenDates.Checked)
            {
                MdlAuto.StrRptName = "Reports//PartLedger.rpt";
                DateTime stdate = Convert.ToDateTime(DTPFrom.Text);
                DateTime enddate = Convert.ToDateTime(DTPTo.Text);
                if (txtBased.Text == "")
                {
                    strFormula = "({Tbl_PartLedger.TransDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ItemLedger.TransDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = "";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
                else
                {
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = ("({Tbl_PartLedger.ItemCode} = '") + txtBased.Text + "')";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
            }

        }


        private void SubConLedger()
        {
            string strFormula;
            if (OptAll.Checked)
            {
                MdlAuto.StrRptName = "Reports//SubConLedger.rpt";
                BL.ItemLedger(txtOption.Text, "", "", "", "All");
                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, "", "all", "", "", 0, "");
                frmrep.Show();

            }
            else if (OptParticular.Checked)
            {
                MdlAuto.StrRptName = "Reports//SubConLedger.rpt";
                BL.ItemLedger(txtOption.Text, "", "", txtBased.Text, "Particular");
                strFormula = ("({Tbl_SubConLedger.ItemCode} = '") + txtOption.Text + "')";
                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", "", "", 0, "");
                frmrep.Show();
            }


            else if ((OptBetweenDates.Checked) && ((ChkCumulative.Checked == true)))
            {
                MdlAuto.StrRptName = "Reports//SubConLedgerCum.rpt";
                DateTime stdate = Convert.ToDateTime(DTPFrom.Text);
                DateTime enddate = Convert.ToDateTime(DTPTo.Text);
                if (txtBased.Text == "")
                {
                    //strFormula = "({Tbl_ItemLedger.TransDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ItemLedger.TransDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                    strFormula = "";
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
                else
                {
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = ("({Tbl_SubConLedger.ItemCode} = '") + txtBased.Text + "')";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
            }

            else if (OptBetweenDates.Checked)
            {
                MdlAuto.StrRptName = "Reports//SubConLedger.rpt";
                DateTime stdate = Convert.ToDateTime(DTPFrom.Text);
                DateTime enddate = Convert.ToDateTime(DTPTo.Text);
                if (txtBased.Text == "")
                {
                    strFormula = "({Tbl_SubConLedger.TransDt}>=CDateTime(" + Convert.ToString((Convert.ToDateTime(stdate).Year)) + "," + Convert.ToString((Convert.ToDateTime(stdate).Month)) + "," + Convert.ToString(Convert.ToDateTime(stdate).Day) + ",00,00,00) and {Tbl_ItemLedger.TransDt}<=CDateTime(" + Convert.ToString(Convert.ToDateTime(enddate).Year) + "," + Convert.ToString(Convert.ToDateTime(enddate).Month) + "," + Convert.ToString(Convert.ToDateTime(enddate).Day) + ",00,00,00) )  ";
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = "";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
                else
                {
                    BL.ItemLedger(txtOption.Text, txtdtfrom.Text, txtdtto.Text, txtBased.Text, "BetweenDates");
                    strFormula = ("({Tbl_SubConLedger.ItemCode} = '") + txtBased.Text + "')";
                    FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, strFormula, "Bt", Convert.ToString(stdate), Convert.ToString(enddate), MdlAuto.intOptBet, "");
                    frmrep.Show();
                }
            }

        }

        private void CmbAccountYear_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (MdlAuto.StrReportVar == "InvoiceRet")
            {
                txtOption.Clear();
                txtBased.Clear();
                txtdtfrom.Text = "01/04/" + SW.STGenAccYear().ToString().Substring(0, 4);
                if (MdlAuto.CompanyName == "MK AUTOCOMPONENTS PVT LTD" || MdlAuto.CompanyName == "GOKUL AUTOTECH PVT LTD" || MdlAuto.CompanyName == "METALLIC BELLOWS (INDIA) PVT.LTD.")
                {
                    String S = SW.SWGet_Name("SignPassWord", "Tbl_InvoiceSettingScreen", "1", "1");
                    if (S == "Yes")
                    {
                        groupBox3.Visible = true;
                    }
                    else
                    {
                        groupBox3.Visible = false;
                    }
                }
                //if (CmbAccountYear.Text == "Labour")
                //{
                //    txtOption.Clear();
                //    txtBased.Clear();
                //    txtdtfrom.Text = "01/04/" + SW.STGenAccYear().ToString().Substring(0, 4);
                //}
                //else if (CmbAccountYear.Text == "Manufacturing")
                //{
                //    txtOption.Clear();
                //    txtBased.Clear();
                //    txtdtfrom.Text = "01/04/" + SW.STGenAccYear().ToString().Substring(0, 4);
                //}
                //else if (CmbAccountYear.Text == "Scrap")
                //{
                //    txtOption.Clear();
                //    txtBased.Clear();
                //    txtdtfrom.Text = "01/04/" + SW.STGenAccYear().ToString().Substring(0, 4);
                //}
                //else if (CmbAccountYear.Text == " ")
                //{
                //    txtOption.Clear();
                //    txtBased.Clear();
                //    txtdtfrom.Text = "01/04/" + SW.STGenAccYear().ToString().Substring(0, 4);
                //}
            }


            if (CmbAccountYear.Text == "SalaryTransferBank")
            {
                LblFrom.Text = "Month";
                LblTo.Text = "Year";
                LblFrom.Visible = true;
                LblTo.Visible = true;
                CmbMonth.Visible = true;
                TxtYear.Visible = true;
                TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
                CmbMonth.Focus();
            }
            if (CmbAccountYear.Text == "VPPPayable")
            {
                TxtYear.Text = MdlAuto.StrAccYear;
                LblTo.Text = "Year";
                LblTo.Visible = true;
                TxtYear.Visible = true;
                CmbMonth.Visible = false;
                LblFrom.Visible = false;
                TxtYear.Clear();
                TxtYear.Text = MdlAuto.StrAccYear;
            }

            if (CmbAccountYear.Text == "LTAProcess")
            {
                TxtYear.Text = MdlAuto.StrAccYear;
                LblTo.Text = "Year";
                LblTo.Visible = true;
                TxtYear.Visible = true;
                CmbMonth.Visible = false;
                LblFrom.Visible = false;
                TxtYear.Clear();
                TxtYear.Text = MdlAuto.StrAccYear;
            }
            if (CmbAccountYear.Text == "MedicalProcess")
            {
                TxtYear.Text = MdlAuto.StrAccYear;
                LblTo.Text = "Year";
                LblTo.Visible = true;
                TxtYear.Visible = true;
                CmbMonth.Visible = false;
                LblFrom.Visible = false;
                TxtYear.Clear();
                TxtYear.Text = MdlAuto.StrAccYear;
            }
            if (MdlAuto.StrReportVar == "GateInwardSupplier")
            {
                txtOption.Clear();
            }

            if (MdlAuto.StrReportVar == "SubGrn" )
            {
                txtOption.Clear();
            }
            else if (MdlAuto.StrReportVar == "SCDC" )
            {
                txtOption.Clear();
                txtBased.Clear();
            }
        }

        private void CmbAccountYear_Enter(object sender, EventArgs e)
        {
            CmbAccountYear.Items.Clear();
            if (MdlAuto.StrReportVar == "InvoiceRet")
            {
                CmbAccountYear.Items.Add("Manufacturing");
                CmbAccountYear.Items.Add("Labour");
                CmbAccountYear.Items.Add("Scrap");
                CmbAccountYear.Items.Add("Supplementry");
                CmbAccountYear.Items.Add("Purchase Return");
                CmbAccountYear.Items.Add("General");
                CmbAccountYear.Items.Add("Trading");
                CmbAccountYear.Items.Add("Service");
                CmbAccountYear.Items.Add("NPD");
                CmbAccountYear.Items.Add("PerformaInvoice");
            }
            if (MdlAuto.StrReportVar == "SalaryTransferBank")
            {
                CmbAccountYear.Items.Add("SalaryTransferBank");
                CmbAccountYear.Items.Add("VPPPayable");
                CmbAccountYear.Items.Add("LTAProcess");
                CmbAccountYear.Items.Add("MedicalProcess");
            }
            if (MdlAuto.StrReportVar == "DNote")
            {
                if (MdlAuto.CompanyName != "RJ")
                {
                    CmbAccountYear.Items.Add("Against Ref");
                    CmbAccountYear.Items.Add("New Ref");
                    CmbAccountYear.Items.Add("Supplementary");
                }
            }

            if (MdlAuto.StrReportVar == "FlashReportNew")
            {
                CmbAccountYear.Items.Add("Supplier");
                CmbAccountYear.Items.Add("SubContractor");
                CmbAccountYear.Items.Add("Customer");
                 
            }

            if (MdlAuto.StrReportVar == "SubGrn" || MdlAuto.StrReportVar == "SCDC")
            {
                CmbAccountYear.Items.Add("General");
                CmbAccountYear.Items.Add("Shearing");
                CmbAccountYear.Items.Add("Warehouse");
                CmbAccountYear.Items.Add("NPD");
                CmbAccountYear.Items.Add("Tool");
                CmbAccountYear.Items.Add("Discrete");
                CmbAccountYear.Items.Add("Laser");
                if (MdlAuto.StrReportVar == "SCDC")
                {
                    CmbAccountYear.Items.Add("SubContractor Item");
                }
            }

            if (MdlAuto.StrReportVar == "GateInwardSupplier" || MdlAuto.StrReportVar == "GateInwardCustomer" || MdlAuto.StrReportVar == "GateInwardRetGRN" || MdlAuto.StrReportVar == "GateInwardSubContractor" || MdlAuto.StrReportVar == "GateInwardBoth" || MdlAuto.StrReportVar == "GateInwardSalesReturn")
            {
                
                CmbAccountYear.Items.Add("GateInwardSupplier");
                CmbAccountYear.Items.Add("GateInwardCustomer");
                CmbAccountYear.Items.Add("GateInwardRetGRN");
                CmbAccountYear.Items.Add("GateInwardSubContractor");
                CmbAccountYear.Items.Add("GateInwardBoth");
                CmbAccountYear.Items.Add("GateInwardSalesReturn");
            }
            if (MdlAuto.StrReportVar == "MaintainenceCheckList")
            {
                CmbAccountYear.Items.Add("Monthly");
                CmbAccountYear.Items.Add("Weekly");
                CmbAccountYear.Items.Add("Daily");
            }

        }

        private void LblAccountYear_Click(object sender, EventArgs e)
        {

        }

        private void ChkInvoice_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkInvoice.Checked == true)
            {
                MdlAuto.StrRptName = "Reports//InvoiceNew3.rpt";
                FrmRptView frmrep = new FrmRptView(MdlAuto.StrRptName, "", "all", "", "", 0, "");
                frmrep.Show();
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
           
        }

        private void TxtPassWord_Leave(object sender, EventArgs e)
        {
            //DataTable dt = new DataTable();
            //DataTable dt1 = new DataTable();
            //dt = BL.PassWord("SelectHd", TxtPassWord.Text);
            //if (dt.Rows.Count > 0)
            //{
            //    DataTable DtData7 = new DataTable();
            //    DtData7.Columns.Add(new DataColumn("PassWord", typeof(String)));
            //    DRow = DtData7.NewRow();
            //    DRow["PassWord"] = Convert.ToString(TxtPassWord.Text);
            //    DtData7.Rows.Add(DRow);
            //    dt1 = BL.PassWordScreen("PassWord", DtData7);

            //    if (dt.Rows[0]["PASS_WORD"].ToString() == dt1.Rows[0]["PassWord"].ToString())
            //    {
            //        SW.SWUpdate("Tbl_Password", "CHR", "1");
                  
            //    }
            //    else
            //    {
            //        SW.SWUpdate("Tbl_Password", "CHR", "0");
                    
            //    }
            //}
        }

       

    }
}