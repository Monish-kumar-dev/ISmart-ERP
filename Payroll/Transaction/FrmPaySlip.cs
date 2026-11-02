using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;
using System.Diagnostics;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;

namespace SWOT_MFG
{
    public partial class FrmPaySlip : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        public FrmPaySlip()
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

        private void FrmPaySlip_Load(object sender, EventArgs e)
        {
            String sYear = DateTime.Now.Year.ToString();
            TxtYear.Text = sYear;

            if (MdlAuto.EmployeeReport == 1)
            {
                CmbEmpcat.Enabled = false;
                TxtContractCode.Enabled = false;
                TxtContractName.Enabled = false;
                TxtEmployeeCode.Enabled = false;
                TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
            }
        }

        private void FrmPaySlip_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmPaySlip_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SWCntrlsClear(this);
                CmbMonth.SelectedIndex = -1;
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {



                //case "Employee":
                //    //if (!string.IsNullOrEmpty(CmbMonth.Text))
                //    //{
                //        SW.SWComSearch("select distinct A.EmployeeCode,B.EmployeeName from Tbl_SalaryProcessCheck A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.PMonth='" + CmbMonth.Text + "' and A.PYear='" + TxtYear.Text + "'", "Employee", "A.EmployeeCode", "B.EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    //}
                //    //else
                //    //{
                //    //    SW.SWComSearch("select distinct A.EmployeeCode,B.EmployeeName from Tbl_SalaryProcess A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.PYear='" + TxtYear.Text + "'", "Employee", "A.EmployeeCode", "B.EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    //}
                //    break;

                case "Employee":
                    //string Str = "Select distinct b.EmployeeCode,b.EmployeeName,b.SwapCardNo from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b  WHERE a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "'";
                    string Str = "Select distinct b.SwapCardNo,b.EmployeeName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b  WHERE a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "'";
                   

                    if (TxtContractCode.Text != "")
                    {
                        Str += "and b.ContractCode='" + TxtContractCode.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        Str += "and b.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }
                    SW.SWComSearch(Str, "Employee", "b.SwapCardNo", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ContractWorker":
                     Str = "Select distinct c.ContractCode,c.VendorCode,c.VendorName from tbl_SalaryProcessCheck a, Tbl_EmployeeMaster b,Tbl_ContractWorker c  WHERE b.ContractCode=c.ContractCode and a.EmployeeCode=b.EmployeeCode and a.PMonth='" + CmbMonth.Text + "' and a.PYear='" + TxtYear.Text + "'";


                    if (TxtEmployeeCode.Text != "")
                    {
                        Str += "and a.EmployeeCode='" + TxtEmployeeCode.Text + "'";
                    }
                    if (CmbEmpcat.Text != "")
                    {
                        Str += "and b.EmployeeCategory='" + CmbEmpcat.Text + "'";
                    }
                    SW.SWComSearch(Str, "ContractWorker", "c.ContractCode", "c.VendorCode", this, "where", "Contract Code", "Vendor Code", "Asc", "c.VendorName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                //case "ContractWorker":
                //    SW.SWComSearch("select ContractCode,VendorCode,VendorName from Tbl_ContractWorker", "ContractWorker", "ContractCode", "VendorCode", this, "where", "Contract Code", "Vendor Code", "Asc", "VendorName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;


            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Employee":
                    TxtEmployeeCode.Text = FrmView.listvar;
                    break;

                case "ContractWorker":
                    TxtContractCode.Text = FrmView.listvar;
                    TxtContractName.Text = FrmView.ListSubVar1;
                    break;
            }
        }


        private void BtnPreView_Click(object sender, EventArgs e)
        {
            try
            {
                
                
                DataTable DT = new DataTable();
                 if (SW.ValidateForm(this))
                 {
                     string isReload = "";
                     isReload = SW.SWGet_NameTwo("PMonth", "Tbl_SalaryProcessCheck", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text);
                     if (!string.IsNullOrEmpty(isReload))
                     {
                         isReload = SW.SWGet_NameTwo("PMonth", "Tbl_PaySlip", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text);
                         if (string.IsNullOrEmpty(isReload))
                         {
                             MessageBox.Show("Please reload the payslip");
                             return;
                         }
                     }
                     else
                     {
                         MessageBox.Show("Please process the salary for this month");
                         return;
                     }

                     String strFormula = "";

                     BL.SelectPaySlipcryst(TxtEmployeeCode.Text, CmbMonth.Text, TxtYear.Text, 0, "");
                     strFormula = ("({Tbl_PaySlip.PMonth} = '") + CmbMonth.Text + "')";
                     strFormula = strFormula + " and ({Tbl_PaySlip.PYear}='" + TxtYear.Text + "')";
                     String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmployeeCode.Text);

                     if (TxtEmployeeCode.Text != "")
                     {
                        // strFormula = strFormula + " and ({Tbl_PaySlip.EmployeeCode}='" + TxtEmployeeCode.Text + "')";

                         strFormula = strFormula + " and ({Tbl_PaySlip.EmployeeCode}='" + EmployeeCode + "')";
                     }
                     if (CmbEmpcat.Text != "")
                     {
                         strFormula = strFormula + " and ({Tbl_EmployeeMaster.EmployeeCategory}='" + CmbEmpcat.Text + "')";
                     }
                     if (TxtContractCode.Text != "")
                     {
                         strFormula = strFormula + " and ({Tbl_EmployeeMaster.ContractCode}='" + TxtContractCode.Text + "')";
                     }

                     FrmRptView FrmRptView = new FrmRptView("Reports//PaySlip.rpt", strFormula, "Bt", "", "", 0, "Pay Slip");
                     FrmRptView.Show();

                 }




                 //DataTable DT = new DataTable();
                 //if (SW.ValidateForm(this))
                 //{
                 //    string isReload = "";
                 //    isReload = SW.SWGet_NameTwo("PMonth", "Tbl_SalaryProcessCheck", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text);
                 //    if (!string.IsNullOrEmpty(isReload))
                 //    {
                 //        isReload = SW.SWGet_NameTwo("PMonth", "Tbl_PaySlipHd", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text);
                 //        if (string.IsNullOrEmpty(isReload))
                 //        {
                 //            // MessageBox.Show("Please reload the payslip");
                 //            return;
                 //        }
                 //    }
                 //    else
                 //    {
                 //        MessageBox.Show("Please process the salary for this month");
                 //        return;
                 //    }

                 //    String strFormula = "";

                 //    //BL.SelectPaySlipCTC(TxtEmployeeCode.Text, CmbMonth.Text, TxtYear.Text, CmbMonth.SelectedIndex + 1);


                 //    strFormula = ("({Tbl_PaySlipHd.PMonth} = '") + CmbMonth.Text + "')";
                 //    strFormula = strFormula + " and ({Tbl_PaySlipHd.PYear}='" + TxtYear.Text + "')";
                 //    if (TxtEmployeeCode.Text != "")
                 //    {
                 //        strFormula = strFormula + " and ({Tbl_PaySlipHd.EmployeeCode}='" + TxtEmployeeCode.Text + "')";
                 //    }
                 //    if (CmbEmpcat.Text != "")
                 //    {
                 //        strFormula = strFormula + " and ({Tbl_EmployeeMaster.EmployeeCategory}='" + CmbEmpcat.Text + "')";
                 //    }
                 //    if (TxtContractCode.Text != "")
                 //    {
                 //        strFormula = strFormula + " and ({Tbl_EmployeeMaster.ContractCode}='" + TxtContractCode.Text + "')";
                 //    }

                 //    FrmRptView FrmRptView = new FrmRptView("Reports//PaySlip.rpt", strFormula, "Bt", "", "", 0, "Pay Slip");
                 //    FrmRptView.Show();

                 //}


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtYear.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtYear.Text.Length != 4)
                {
                    MessageBox.Show("Enter Valid Year", CompanyName);
                    TxtYear.Clear();
                    TxtYear.Focus();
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

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtYear.Text != "" && CmbMonth.Text != "")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlip");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Month and Year should not be empty");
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

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtEmployeeCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (TxtYear.Text != "" && CmbMonth.Text != "")
                        {
                            Callsearch("Employee");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlip");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Month and Year should not be empty");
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtYear.Text != "" && CmbMonth.Text != "")
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlip");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Month and Year should not be empty");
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

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnGeneratePaySlip_Click(object sender, EventArgs e)
        {
            try
            {
              
                if (SW.ValidateForm(this))
                {
                    progressBar1.Value = 0;
                    progressBar1.Visible = true;
                    progressBar1.Maximum = 100000;
                    progressBar1.Step = 1;
                    for (int j = 0; j < 100000; j++)
                    {
                        progressBar1.PerformStep();
                    }
                    ShowRpt();
                    progressBar1.Visible = false;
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

        ReportDocument cryRpt;
        private void ShowRpt()
        {
            SW.Readinifile();
            String PathLocation = String.Format("{0}\\PaySlip\\", Path.GetDirectoryName(Application.ExecutablePath));
            if (TxtEmployeeCode.Text != "")
            {
                String reportPath = String.Format("{0}\\Reports\\PaySlip.rpt", Path.GetDirectoryName(Application.ExecutablePath));
                cryRpt = new ReportDocument();
                cryRpt.Load(reportPath);
                cryRpt.DataDefinition.FormulaFields[0].Text = "'" + SW.strCompanyName + "' ";
                cryRpt.DataDefinition.FormulaFields[2].Text = "'" + CmbMonth.Text + "' ";
                cryRpt.DataDefinition.FormulaFields[3].Text = "'" + TxtYear.Text + "' ";
                cryRpt.DataDefinition.FormulaFields[4].Text = "'" + TxtEmployeeCode.Text + "' ";
                ExportOptions CrExportOptions;
                DiskFileDestinationOptions CrDiskFileDestinationOptions = new DiskFileDestinationOptions();
                PdfRtfWordFormatOptions CrFormatTypeOptions = new PdfRtfWordFormatOptions();
                CrDiskFileDestinationOptions.DiskFileName = PathLocation +"" + TxtEmployeeCode.Text + CmbMonth.Text + TxtYear.Text + ".pdf";
                CrExportOptions = cryRpt.ExportOptions;
                {
                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                }
                ConnectionInfo connectionInfo = new ConnectionInfo();
                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                connectionInfo.UserID = SW.ini_USERID.Trim();
                connectionInfo.Password = SW.ini_PASSWORD.Trim();
                SetDBLogonForReport(connectionInfo, cryRpt);
                cryRpt.Export();
                cryRpt.Close();
                SqlConnection con = SW.SwotConnection();
                con.Open();
                string qry1 = "USPI_Payslip '" + CmbMonth.Text + "','" + TxtYear.Text + "','" + TxtEmployeeCode.Text + "','" + PathLocation + "'";
                SqlCommand cmd = new SqlCommand(qry1, con);
                SqlDataReader dr = cmd.ExecuteReader();
                con.Close();  
            }
            else
            {
                SqlConnection con = SW.SwotConnection();
                con.Open();
                string _sql = "select count(*) Counts from Tbl_SalaryProcess where PMonth='" + CmbMonth.Text + "' And PYear='" + TxtYear.Text + "'";
                SqlCommand cmd = new SqlCommand(_sql, con);
                int _Counts = Convert.ToInt32(cmd.ExecuteScalar());
                con.Close();
                int i = 1;
                while (i <= _Counts)
                {
                    String reportPath = String.Format("{0}\\Reports\\PaySlip.rpt", Path.GetDirectoryName(Application.ExecutablePath));
                    cryRpt = new ReportDocument();
                    cryRpt.Load(reportPath);
                    con.Open();
                    _sql = "Select EmployeeCode From(select EmployeeCode,ROW_NUMBER() over (order by EmployeeCode)  Row from Tbl_SalaryProcess where PMonth='" + CmbMonth.Text + "' And PYear='" + TxtYear.Text + "')a Where Row=" + i + "";
                    cmd = new SqlCommand(_sql, con);
                    String EmployeeCode= Convert.ToString(cmd.ExecuteScalar());
                    con.Close();
                    cryRpt.DataDefinition.FormulaFields[0].Text = "'" + SW.strCompanyName + "' ";
                    cryRpt.DataDefinition.FormulaFields[2].Text = "'" + CmbMonth.Text + "' ";
                    cryRpt.DataDefinition.FormulaFields[3].Text = "'" + TxtYear.Text + "' ";
                    cryRpt.DataDefinition.FormulaFields[4].Text = "'" + EmployeeCode + "' ";
                    ExportOptions CrExportOptions;
                    DiskFileDestinationOptions CrDiskFileDestinationOptions = new DiskFileDestinationOptions();
                    PdfRtfWordFormatOptions CrFormatTypeOptions = new PdfRtfWordFormatOptions();
                    CrDiskFileDestinationOptions.DiskFileName = PathLocation + "" + EmployeeCode + CmbMonth.Text + TxtYear.Text + ".pdf";
                    CrExportOptions = cryRpt.ExportOptions;
                    {
                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                    }
                    ConnectionInfo connectionInfo = new ConnectionInfo();
                    connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                    connectionInfo.UserID = SW.ini_USERID.Trim();
                    connectionInfo.Password = SW.ini_PASSWORD.Trim();
                    SetDBLogonForReport(connectionInfo, cryRpt);
                    cryRpt.Export();
                    cryRpt.Close();
                    con = SW.SwotConnection();
                    con.Open();
                    string qry1 = "USPI_Payslip '" + CmbMonth.Text + "','" + TxtYear.Text + "','" + EmployeeCode + "','" + PathLocation + "'";
                    cmd = new SqlCommand(qry1, con);
                    SqlDataReader dr = cmd.ExecuteReader();
                    con.Close();  
                    i = i + 1;
                }
            }
            //cryRpt.PrintToPrinter(2, true, 1, 2);
        }

        private void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            Tables tables = reportDocument.Database.Tables;
            foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
            {
                TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                tableLogonInfo.ConnectionInfo = connectionInfo;
                table.ApplyLogOnInfo(tableLogonInfo);
            }
        }

        private void BtnReload_Click(object sender, EventArgs e)
        {
            if (SW.ValidateForm(this))
            {
                BtnReload.Enabled = false;
                BL.SelectSalaryProcess("", CmbMonth.Text, TxtYear.Text, "", "1", "Payslip");
                MessageBox.Show("Reloaded sucessfully");
                BtnReload.Enabled = true;
            }
        }

        private void GrpBox_Enter(object sender, EventArgs e)
        {

        }

        private void TxtContractCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtYear.Text != "" && CmbMonth.Text != "")
            {
                Callsearch("ContractWorker");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlip");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Month and Year should not be empty");
            }
        }

        private void TxtContractCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtYear.Text != "" && CmbMonth.Text != "")
                    {
                        Callsearch("ContractWorker");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlip");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Month and Year should not be empty");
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

        private void TxtContractCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (TxtYear.Text != "" && CmbMonth.Text != "")
                {
                    Callsearch("ContractWorker");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlip");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Month and Year should not be empty");
                }
            }
            e.Handled = true;
        }

        private void CmbEmpcat_SelectedIndexChanged(object sender, EventArgs e)
        {

            TxtContractCode.Clear();
            TxtContractName.Clear();
            TxtEmployeeCode.Clear();

        }

    }
}