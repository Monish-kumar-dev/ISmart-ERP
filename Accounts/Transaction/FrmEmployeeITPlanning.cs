using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmEmployeeITDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        

        String StrAction, StrErrorResult;

        System.Data.DataTable dt = new System.Data.DataTable();

        public FrmEmployeeITDetails()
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

        private void GrdCalculation1()
        {
            Double Amount = 0.00, TotalAmount = 0.00;
            for (int i = 0; i < GrdDeduction.RowCount - 1; i++)
            {
                Amount = Convert.ToDouble(GrdDeduction.Rows[i].Cells[1].Value);
                TotalAmount = TotalAmount + Amount;

            }
            TxtTotalDeduction.Text = TotalAmount.ToString();

        }

        private void GrdCalculation2()
        {
            Double Amount = 0.00, TotalAmount = 0.00;
            for (int i = 0; i < GrdDeduction.RowCount - 1; i++)
            {
                Amount = Convert.ToDouble(GrdDeduction.Rows[i].Cells[2].Value);
                TotalAmount = TotalAmount + Amount;

            }
            TxtActualAmount.Text = TotalAmount.ToString();

        }

        private void GrdCalculation3()
        {
            Double Amount = 0.00, TotalAmount = 0.00;
            for (int i = 0; i < GrdInvestment.RowCount - 1; i++)
            {
                Amount = Convert.ToDouble(GrdInvestment.Rows[i].Cells[1].Value);
                TotalAmount = TotalAmount + Amount;

            }
            TxtTotInvestments.Text = TotalAmount.ToString();

        }
        private void GrdCalculation4()
        {
            Double Amount = 0.00, TotalAmount = 0.00;
            for (int i = 0; i < GrdInvestment.RowCount - 1; i++)
            {
                Amount = Convert.ToDouble(GrdInvestment.Rows[i].Cells[2].Value);
                TotalAmount = TotalAmount + Amount;

            }
            TxtActualAmount2.Text = TotalAmount.ToString();

        }

        private void FrmEmployeeIncomeTax_FormClosing(object sender, FormClosingEventArgs e)
        {
           
        }

        private void FrmEmployeeIncomeTax_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void FrmEmployeeIncomeTax_Activated(object sender, EventArgs e)
        {
            
        }

        //public void digit()
        //{
        //    try
        //    {
               
        //        if (TxtHRA.Text == "") TxtHRA.Text = "0.00";
        //        if (TxtConveyance.Text == "") TxtConveyance.Text = "0.00";
        //        if (TxtMedical.Text == "") TxtMedical.Text = "0.00";
        //        if (TxtTotalDeduction10.Text == "") TxtTotalDeduction10.Text = "0.00";
               
        //        if (TxtGrossTotalIncome.Text == "") TxtGrossTotalIncome.Text = "0.00";
        //        if (TxtTotalDeduction80.Text == "") TxtTotalDeduction80.Text = "0.00";
        //        if (TxtTotalIncome.Text == "") TxtTotalIncome.Text = "0.00";
        //        if (TxtTaxOnTotalIncome.Text == "") TxtTaxOnTotalIncome.Text = "0.00";
        //        if (TxtED.Text == "") TxtED.Text = "0.00";
        //        if (TxtNetTaxPayable.Text == "") TxtNetTaxPayable.Text = "0.00";
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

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
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        LblAmount.Visible = false;
                        TxtAmount1.Visible = false;
                        TxtAmount2.Visible = false;
                        TxtAmount3.Visible = false;
                        label1.Visible = false;
                        label2.Visible = false;
                        label3.Visible = false;
                        label9.Visible = false;
                        label10.Visible = false;
                        label11.Visible = false;
                        label12.Visible = false;
                        TxtAmount4.Visible = false;
                        TxtAmount5.Visible = false;
                        TxtAmount6.Visible = false;
                        TxtAmount7.Visible = false;
                        LblAmount1.Visible = false;
                        TxtProAmount1.Visible = false;
                        TxtProAmount2.Visible = false;
                        TxtProAmount3.Visible = false;
                        label22.Visible = false;
                        label23.Visible = false;
                        label24.Visible = false;
                        GrdEnterDeduction.Visible = false;
                        FillDeduction();
                        FillInvestment();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "IT Planning");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    
                    TxtAccountingYear.Text = MdlAuto.StrAccYear;
                    StrAction = "Save";
                    if (MdlAuto.StrAdd == "0")
                    {
                        BtnSubmit.Enabled = false;
                    }
                    else
                    {
                        BtnSubmit.Enabled = true;
                    }

                    //GrpHRA.Visible = false;
                    //GrpHRA.SendToBack();
                    LblAmount.Visible = false;
                    TxtAmount1.Visible = false;
                    TxtAmount2.Visible = false;
                    TxtAmount3.Visible = false;
                    label1.Visible = false;
                    label2.Visible = false;
                    label3.Visible = false;
                    label9.Visible = false;
                    label10.Visible = false;
                    label11.Visible = false;
                    label12.Visible = false;
                    TxtAmount4.Visible = false;
                    TxtAmount5.Visible = false;
                    TxtAmount6.Visible = false;
                    TxtAmount7.Visible = false;
                    LblAmount1.Visible = false;
                    TxtProAmount1.Visible = false;
                    TxtProAmount2.Visible = false;
                    TxtProAmount3.Visible = false;
                    label22.Visible = false;
                    label23.Visible = false;
                    label24.Visible = false;
                    GrdEnterDeduction.Visible = false;
                    FillDeduction();
                    FillInvestment();
                    TxtEmployeeCode.Focus();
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

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String StrFlagtype = "";
                if (StrAction == "Save")
                {
                    StrFlagtype = "Insert";
                    Insert(StrFlagtype);
                }
                else if (StrAction == "Update")
                {
                    StrFlagtype = "Update";
                    Insert(StrFlagtype);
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

        private void Insert(String Type)
        {
            try
            {
                System.Data.DataTable Data = new System.Data.DataTable();
                System.Data.DataTable DataAllocate = new System.Data.DataTable();
                DataRow Datarow = null;
                System.Data.DataTable Data1 = new System.Data.DataTable();
                System.Data.DataTable DataAllocate1 = new System.Data.DataTable();
                DataRow Datarow1 = null;
                Data.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
                Data.Columns.Add(new DataColumn("Deduction", typeof(String)));
                Data.Columns.Add(new DataColumn("ProposedAmount", typeof(String)));
                Data.Columns.Add(new DataColumn("ActualAmount", typeof(String)));
                Data.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 0; i < GrdDeduction.Rows.Count - 1; i++)
                {
                    Datarow = Data.NewRow();
                    Datarow["EmployeeCode"] = TxtEmployeeCode.Text;
                    Datarow["Deduction"] = GrdDeduction.Rows[i].Cells[0].Value;
                    Datarow["ProposedAmount"] = GrdDeduction.Rows[i].Cells[1].Value;
                    Datarow["ActualAmount"] = GrdDeduction.Rows[i].Cells[2].Value;
                    Datarow["SlNo"] = i + 1;
                    Data.Rows.Add(Datarow);
                    DataAllocate = Data;
                }

                Data1.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
                Data1.Columns.Add(new DataColumn("Investment", typeof(String)));
                Data1.Columns.Add(new DataColumn("ProposedAmount", typeof(String)));
                Data1.Columns.Add(new DataColumn("ActualAmount", typeof(String)));
                Data1.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 0; i < GrdInvestment.Rows.Count - 1; i++)
                {
                    Datarow1 = Data1.NewRow();
                    Datarow1["EmployeeCode"] = TxtEmployeeCode.Text;
                    Datarow1["Investment"] = GrdInvestment.Rows[i].Cells[0].Value;
                    Datarow1["ProposedAmount"] = GrdInvestment.Rows[i].Cells[1].Value;
                    Datarow1["ActualAmount"] = GrdInvestment.Rows[i].Cells[2].Value;
                    Datarow1["SlNo"] = i + 1;
                    Data1.Rows.Add(Datarow1);
                    DataAllocate1 = Data1;
                }
            //    digit();

                dt = BL.EmployeeITDetails(TxtEmployeeCode.Text, TxtEmployeeName.Text, TxtAccountingYear.Text, TxtPANNo.Text, CobHouse.Text, CobInterest.Text, CobOther.Text,
                    TxtAmount1.Text, TxtAmount2.Text, TxtAmount3.Text,CobIncome.Text,CobProfessional.Text,CobProvidend.Text,CobTax.Text,TxtAmount4.Text,
                    TxtAmount5.Text,TxtAmount6.Text,TxtAmount7.Text,CobHRA1.Text,CobHRA2.Text,CobHRA3.Text,CobHRA4.Text,CobHRA5.Text,TxtTotalDeduction.Text,TxtTotInvestments.Text,SWOT_MFG.MdlAuto.StrUserName,
                    (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DataAllocate, DataAllocate1,TxtProAmount1.Text,TxtProAmount2.Text,TxtProAmount3.Text,CobApplicable.Text,TxtActualAmount.Text,TxtActualAmount2.Text);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    //ReportDocument cryRpt;
                    //SW.Readinifile();
                    //String PathLocation = String.Format("{0}\\EmployeeIncomeTax\\", Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath));
                    //String reportPath = String.Format("{0}\\Reports\\EmployeeIncomeTax.rpt", Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath));
                    //cryRpt = new ReportDocument();
                    //cryRpt.Load(reportPath);
                    //cryRpt.DataDefinition.FormulaFields[0].Text = "'" + SW.strCompanyName + "' ";

                    //String strFormula = ("({Tbl_EmployeeIncomeTaxHt.AccountingYear} = '") + TxtAccountingYear.Text + "')";
                    //strFormula = strFormula + (" and ({Tbl_EmployeeIncomeTaxHt.EmployeeCode} = '") + TxtEmployeeCode.Text + "')";

                    //ExportOptions CrExportOptions;
                    //DiskFileDestinationOptions CrDiskFileDestinationOptions = new DiskFileDestinationOptions();
                    //PdfRtfWordFormatOptions CrFormatTypeOptions = new PdfRtfWordFormatOptions();
                    //CrDiskFileDestinationOptions.DiskFileName = PathLocation + "" + TxtEmployeeCode.Text + "_" + TxtAccountingYear.Text + ".pdf";
                    //CrExportOptions = cryRpt.ExportOptions;
                    //{
                    //    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                    //    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                    //    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                    //    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                    //}

                    //ConnectionInfo connectionInfo = new ConnectionInfo();
                    //connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                    //connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                    //connectionInfo.UserID = SW.ini_USERID.Trim();
                    //connectionInfo.Password = SW.ini_PASSWORD.Trim();
                    //SetDBLogonForReport(connectionInfo, cryRpt);
                    //cryRpt.Refresh();
                    //cryRpt.RecordSelectionFormula = strFormula;
                    //cryRpt.Export();
                    ////cryRpt.PrintToPrinter(1, true, 0, 0);
                    //cryRpt.Close();

                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //string qry1 = "USPI_MailEmployeeIncomeTax '" + TxtAccountingYear.Text + "','" + TxtEmployeeCode.Text + "','" + PathLocation + "'";
                    //SqlCommand cmd = new SqlCommand(qry1, con);
                    //SqlDataReader dr = cmd.ExecuteReader();
                    //con.Close();

                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Accounts", "IT Planning");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    if (MdlAuto.StrAdd == "0")
                    {
                        BtnSubmit.Enabled = false;
                    }
                    else
                    {
                        BtnSubmit.Enabled = true;
                    }

                    TxtAccountingYear.Text = MdlAuto.StrAccYear;
                    //GrpHRA.Visible = false;
                    //GrpHRA.SendToBack();
                    FillGrid();
                    FillDeduction();
                    FillInvestment();
                    TxtEmployeeCode.Focus();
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

        public void DisplayHeaderTable(String EmployeeCode, String Type)
        {
            //DataTable dt = new DataTable();
            dt = BL.SelectEmployeeITDetails(EmployeeCode, "SelectHd");
            if (dt.Rows.Count > 0)
            {
                TxtEmployeeCode.Text = dt.Rows[0]["EmployeeCode"].ToString();
                TxtEmployeeName.Text = dt.Rows[0]["EmployeeName"].ToString();
                TxtAccountingYear.Text = dt.Rows[0]["AccountingYear"].ToString();
                TxtPANNo.Text = dt.Rows[0]["PANNo"].ToString();
                CobHouse.Text = dt.Rows[0]["HousePropertyIncome"].ToString();
                CobInterest.Text = dt.Rows[0]["InterestOnHousingLone"].ToString();
                CobOther.Text = dt.Rows[0]["OtherIncome"].ToString();
                TxtAmount1.Text = dt.Rows[0]["Amount1"].ToString();
                TxtAmount2.Text = dt.Rows[0]["Amount2"].ToString();
                TxtAmount3.Text = dt.Rows[0]["Amount3"].ToString();
                CobApplicable.Text = dt.Rows[0]["Applicable"].ToString();
                CobIncome.Text = dt.Rows[0]["Income"].ToString();
                CobProfessional.Text = dt.Rows[0]["Professional"].ToString();
                CobProvidend.Text = dt.Rows[0]["Providend"].ToString();
                CobTax.Text = dt.Rows[0]["Tax"].ToString();
                TxtAmount4.Text = dt.Rows[0]["Amount4"].ToString();
                TxtAmount5.Text = dt.Rows[0]["Amount5"].ToString();
                TxtAmount6.Text = dt.Rows[0]["Amount6"].ToString();
                TxtAmount7.Text = dt.Rows[0]["Amount7"].ToString();
                CobHRA1.Text = dt.Rows[0]["HRAownHouse"].ToString();
                CobHRA2.Text = dt.Rows[0]["HRATakenHouse"].ToString();
                CobHRA3.Text = dt.Rows[0]["HRACat1"].ToString();
                CobHRA4.Text = dt.Rows[0]["HRACat2"].ToString();
                CobHRA5.Text = dt.Rows[0]["HRACat3"].ToString();
                TxtTotalDeduction.Text = dt.Rows[0]["TotDeduct"].ToString();
                TxtTotInvestments.Text = dt.Rows[0]["TotInvest"].ToString();
                TxtProAmount1.Text = dt.Rows[0]["proamount1"].ToString();
                TxtProAmount2.Text = dt.Rows[0]["proamount2"].ToString();
                TxtProAmount3.Text = dt.Rows[0]["proamount3"].ToString();
                TxtActualAmount.Text = dt.Rows[0]["TotActualAmount1"].ToString();
                TxtActualAmount2.Text = dt.Rows[0]["TotActualAmount2"].ToString();
                //TxtAmount1.Text = dt.Rows[0]["Amount1"].ToString();

            }
        }

        public void DisplayDtTable1(String Type)
        {
            //GrdDeduction.Rows.Clear();
            string SCategoryName = Convert.ToString(GrdSEmpITPlan.CurrentRow.Cells[0].Value);
            //DataTable dtdisp = new DataTable();
            dt = BL.SelectEmployeeITDetails(SCategoryName, "DeductionDt");
            if (dt.Rows.Count > 0)
            {
                GrdDeduction.Rows.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdDeduction.Rows.Add();
                    GrdDeduction.Rows[i].Cells[0].Value = dt.Rows[i]["Deduction"].ToString();
                    GrdDeduction.Rows[i].Cells[1].Value = dt.Rows[i]["ProposedAmount"].ToString();
                    GrdDeduction.Rows[i].Cells[2].Value = dt.Rows[i]["ActualAmount"].ToString();
                    
                }
            }

        }

        public void DisplayDtTable2(String Type)
        {
            //GrdInvestment.Rows.Clear();
            string SCategoryName = Convert.ToString(GrdSEmpITPlan.CurrentRow.Cells[0].Value);
            //DataTable dtdisp = new DataTable();
            dt = BL.SelectEmployeeITDetails(SCategoryName, "InvestmentDt");
            if (dt.Rows.Count > 0)
            {
                GrdInvestment.Rows.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdInvestment.Rows.Add();
                    GrdInvestment.Rows[i].Cells[0].Value = dt.Rows[i]["Investment"].ToString();
                    GrdInvestment.Rows[i].Cells[1].Value = dt.Rows[i]["ProposedAmount"].ToString();
                    GrdInvestment.Rows[i].Cells[2].Value = dt.Rows[i]["ActualAmount"].ToString();

                }
            }

        }

        private void FillGrid()
        {
            //GrdSEmpITPlan.Rows.Clear();
            //DataTable dt = new DataTable();
            dt = BL.SelectEmployeeITDetails("", "Fill");
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdSEmpITPlan.Rows.Add();
                //    GrdSEmpITPlan.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
                //    GrdSEmpITPlan.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
                //}
                GrdSEmpITPlan.AutoGenerateColumns = false;
                GrdSEmpITPlan.DataSource = dt;

            }
            else
            {
                GrdSEmpITPlan.AutoGenerateColumns = false;
                GrdSEmpITPlan.DataSource = dt;
                GrdSEmpITPlan.Refresh();
            }
        }
        private void FillGrid1()
        {
           
            dt = BL.SelectEmployeeITDetails("", "Fill1");
            if (dt.Rows.Count > 0)
            {
              
                GrdSEmpITPlan.AutoGenerateColumns = false;
                GrdSEmpITPlan.DataSource = dt;
            }
            else
            {
                GrdSEmpITPlan.AutoGenerateColumns = false;
                GrdSEmpITPlan.DataSource = dt;
                GrdSEmpITPlan.Refresh();
            }
        }

        private void FillDeduction()
        {
            GrdDeduction.Rows.Clear();
            //DataTable dt = new DataTable();
            dt = BL.SelectEmployeeITDetails("", "FillDeduction");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdDeduction.Rows.Add();
                    GrdDeduction.Rows[i].Cells[0].Value = dt.Rows[i]["Deduction"].ToString();
                    //GrdDeduction.Rows[i].Cells[1].Value = dt.Rows[i]["Amount"].ToString();
                }
            }
        }

        private void FillInvestment()
        {
            GrdInvestment.Rows.Clear();
            //DataTable dt = new DataTable();
            dt = BL.SelectEmployeeITDetails("", "FillInvestment");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdInvestment.Rows.Add();
                    GrdInvestment.Rows[i].Cells[0].Value = dt.Rows[i]["Investment"].ToString();
                    //GrdInvestment.Rows[i].Cells[1].Value = dt.Rows[i]["Amount"].ToString();
                }
            }
        }

        private void FillEnterDeduction()
        {
            GrdEnterDeduction.Rows.Clear();
            //DataTable dt = new DataTable();
            dt = BL.SelectEmployeeITDetails("","DisplayDeduction");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdEnterDeduction.Rows.Add();
                    GrdEnterDeduction.Rows[i].Cells[0].Value = dt.Rows[i]["Deduction"].ToString();
                    
                }
            }
        }

        private void FillEnterInvestment()
        {
            GrdEnterInvestment.Rows.Clear();
            //DataTable dt = new DataTable();
            dt = BL.SelectEmployeeITDetails("", "DisplayInvestment");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdEnterInvestment.Rows.Add();
                    GrdEnterInvestment.Rows[i].Cells[0].Value = dt.Rows[i]["Investment"].ToString();

                }
            }
        }

        public void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            try
            {
                Tables tables = reportDocument.Database.Tables;
                foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
                {
                    TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                    tableLogonInfo.ConnectionInfo = connectionInfo;
                    table.ApplyLogOnInfo(tableLogonInfo);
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
                    case "Employee":
                        SW.SWComSearch("Select EmployeeCode,EmployeeName,IDProfNo From Tbl_EmployeeMaster Where WorkingStatus='Active' and EmployeeCode not in(select distinct EmployeeCode  from Tbl_EmployeeITPlanningHd where AccountingYear='"+ SWOT_MFG.MdlAuto.StrAccYear +"' )", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "IDProfNo", "IDProf No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EmployeeIT":
                        SW.SWComSearch("Select EmployeeCode,EmployeeName From Tbl_EmployeeITPlanningHd", "EmployeeIT", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Employee":
                        TxtEmployeeCode.Text = FrmView.listvar;
                        TxtEmployeeName.Text = FrmView.ListSubVar;
                        TxtPANNo.Text = FrmView.ListSubVar1;
                        //TxtRentPaid.Focus();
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

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeIT");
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

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblF1Help.Visible = true;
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
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeIT");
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeIT");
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

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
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

        //private void TxtEmployeeCode_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtEmployeeCode.Text != "")
        //        {
        //            String Temp = "";
        //            Temp = SW.SWGetTblFld("EmployeeCode", "Tbl_EmployeeIncomeTaxHt", "EmployeeCode", TxtEmployeeCode.Text, "AccountingYear", TxtAccountingYear.Text, "", "");
        //            if (Temp == "")
        //            {
        //                Double Salary;
        //                Salary = Convert.ToDouble(SW.SWGetTblFld("Amount", "Tbl_PayElementMapDt", "EmployeeCode", TxtEmployeeCode.Text, "ElementCode", "SALARY", "", ""));
        //                TxtIncome.Text = (Salary * 12).ToString();

        //                DataSet DS = new DataSet();
        //                DS = BL.GetOT(TxtEmployeeCode.Text, TxtAccountingYear.Text);
        //                if (DS.Tables[0].Rows.Count > 0)
        //                {
        //                    TxtOTWages.Text = (Convert.ToDouble(DS.Tables[0].Rows[0][0].ToString())).ToString();
        //                }
        //                else
        //                {
        //                    TxtOTWages.Text = "0.00";
        //                }
        //                DS.Tables.Clear();
        //                StrAction = "Save";
        //                SW.SWFormButtonStatus(this, StrAction);
        //            }
        //            else
        //            {
        //                System.Data.DataTable Dt = new System.Data.DataTable();
        //                Dt = BL.SelectEmployeeIncomTax(TxtEmployeeCode.Text, TxtAccountingYear.Text, "SelectHt");
        //                if (Dt.Rows.Count > 0)
        //                {
        //                    TxtRentPaid.Text = Dt.Rows[0]["RentPaid"].ToString();
        //                    TxtIncome.Text = Dt.Rows[0]["Income"].ToString();
        //                    TxtBonus.Text = Dt.Rows[0]["Bonus"].ToString();
        //                    TxtDA.Text = Dt.Rows[0]["DA"].ToString();
        //                    TxtHRA.Text = Dt.Rows[0]["HRA"].ToString();
        //                    TxtConveyance.Text = Dt.Rows[0]["Conveyance"].ToString();
        //                    TxtMedical.Text = Dt.Rows[0]["Medical"].ToString();
        //                    TxtTaxOnEmployment.Text = Dt.Rows[0]["TaxOnEmployeement"].ToString();
        //                }

        //                GrdDeduction80.Rows.Clear();
        //                System.Data.DataTable Dt1 = new System.Data.DataTable();
        //                Dt1 = BL.SelectEmployeeIncomTax(TxtEmployeeCode.Text, TxtAccountingYear.Text, "SelectDt");
        //                if (Dt1.Rows.Count > 0)
        //                {
        //                    for (int i = 0; i < Dt1.Rows.Count; i++)
        //                    {
        //                        GrdDeduction80.Rows.Add();
        //                        GrdDeduction80.Rows[i].Cells[0].Value = Dt1.Rows[i]["Description"].ToString();
        //                        GrdDeduction80.Rows[i].Cells[1].Value = Dt1.Rows[i]["Amount"].ToString();
        //                    }
        //                }

        //                Double Amount = 0.00, TotalDeduction80 = 0.00;

        //                for (int i = 0; i < GrdDeduction80.RowCount; i++)
        //                {
        //                    Amount = Convert.ToDouble(GrdDeduction80.Rows[i].Cells[1].Value);
        //                    TotalDeduction80 = TotalDeduction80 + Amount;
        //                }
        //                TxtTotalDeduction80.Text = TotalDeduction80.ToString();

        //                DataSet DS = new DataSet();
        //                DS = BL.GetOT(TxtEmployeeCode.Text, TxtAccountingYear.Text);
        //                if (DS.Tables[0].Rows.Count > 0)
        //                {
        //                    TxtOTWages.Text = (Convert.ToDouble(DS.Tables[0].Rows[0][0].ToString())).ToString();
        //                }
        //                else
        //                {
        //                    TxtOTWages.Text = "0.00";
        //                }
        //                DS.Tables.Clear();
        //                StrAction = "Update";
        //                SW.SWFormButtonStatus(this, StrAction);
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        

       

       

        

        

        

        //public void HRACalculation()
        //{
        //    try
        //    {
        //        digit();
        //        Double Rendpaid = Convert.ToDouble(TxtRentPaid.Text), ActualHRA, RentMinus10PerBasic, Salary50PerBasic, Basic;

        //        DataSet DS = new DataSet();
        //        DS = BL.GetElement(TxtEmployeeCode.Text, "BASIC SALARY");
        //        if (DS.Tables[0].Rows.Count > 0)
        //        {
        //            Basic = Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString());
        //        }
        //        else
        //        {
        //            Basic = 0.00;
        //        }
        //        DS.Tables.Clear();

        //        DS = BL.GetElement(TxtEmployeeCode.Text, "HRA");
        //        if (DS.Tables[0].Rows.Count > 0)
        //        {
        //            ActualHRA = Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString()) * 12;
        //        }
        //        else
        //        {
        //            ActualHRA = 0.00;
        //        }
        //        LblActualHRAAmt.Text = ActualHRA.ToString();
        //        DS.Tables.Clear();
        //        DS = BL.GetElement(TxtEmployeeCode.Text, "CA");
        //        if (DS.Tables[0].Rows.Count > 0)
        //        {
        //            TxtConveyance.Text = (Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString()) * 12).ToString();
        //        }
        //        else
        //        {
        //            TxtConveyance.Text = "0.00";
        //        }
        //        DS.Tables.Clear();
        //        DS = BL.GetElement(TxtEmployeeCode.Text, "MA");
        //        if (DS.Tables[0].Rows.Count > 0)
        //        {
        //            TxtMedical.Text = (Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString()) * 12).ToString();
        //        }
        //        else
        //        {
        //            TxtMedical.Text = "0.00";
        //        }
        //        DS.Tables.Clear();

        //        DS = BL.GetElement(TxtEmployeeCode.Text, "PT");
        //        if (DS.Tables[0].Rows.Count > 0)
        //        {
        //            if ((Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString()) * 12) <= 2190)
        //            {
        //                TxtTaxOnEmployment.Text = (Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString()) * 12).ToString();
        //            }
        //            else
        //            {
        //                TxtTaxOnEmployment.Text = "2190";
        //            }
        //        }
        //        else
        //        {
        //            TxtTaxOnEmployment.Text = "0.00";
        //        }
        //        DS.Tables.Clear();

        //        RentMinus10PerBasic = (Rendpaid - ((Basic * 10 / 100.00) * 12));
        //        Salary50PerBasic = (Basic * 50 / 100.00) * 12;
        //        if (RentMinus10PerBasic < 0)
        //        {
        //            LblRentPaid10PerBasicSalaryAmt.Text = "0";
        //        }
        //        else
        //        {
        //            LblRentPaid10PerBasicSalaryAmt.Text = RentMinus10PerBasic.ToString();
        //        }
        //        Lbl50OfBasicSalaryAmt.Text = Salary50PerBasic.ToString();
        //        if (ActualHRA < RentMinus10PerBasic)
        //        {
        //            if (ActualHRA < Salary50PerBasic)
        //            {
        //                TxtHRA.Text = ActualHRA.ToString();
        //            }
        //            else
        //            {
        //                TxtHRA.Text = Salary50PerBasic.ToString();
        //            }
        //        }
        //        else if (RentMinus10PerBasic > 0)
        //        {
        //            if (RentMinus10PerBasic < Salary50PerBasic)
        //            {
        //                TxtHRA.Text = RentMinus10PerBasic.ToString();
        //            }
        //            else
        //            {
        //                TxtHRA.Text = Salary50PerBasic.ToString();
        //            }
        //        }
        //        else if (ActualHRA < Salary50PerBasic)
        //        {
        //            TxtHRA.Text = ActualHRA.ToString();
        //        }
        //        else
        //        {
        //            TxtHRA.Text = Salary50PerBasic.ToString();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //public void TaxOnToalIncomeCalculation(Double TotalIncome)
        //{
        //    try
        //    {
        //        digit();
        //        Double Exemption = 0.00, Slap1From = 0.00, Slap1To = 0.00, Slap1Per = 0.00, Slap2From = 0.00,
        //            Slap2To = 0.00, Slap2Per = 0.00, Slap3From = 0.00, Slap3To = 0.00, Slap3Per = 0.00, TotalIncomes = TotalIncome;
        //        if (TxtAccountingYear.Text != "")
        //        {
        //            Exemption = Convert.ToDouble(SW.SWGet_Name("Exemption", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
        //            Slap1From = Convert.ToDouble(SW.SWGet_Name("Slap1From", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
        //            Slap1To = Convert.ToDouble(SW.SWGet_Name("Slap1To", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
        //            Slap1Per = Convert.ToDouble(SW.SWGet_Name("Slap1Per", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
        //            Slap2From = Convert.ToDouble(SW.SWGet_Name("Slap2From", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
        //            Slap2To = Convert.ToDouble(SW.SWGet_Name("Slap2To", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
        //            Slap2Per = Convert.ToDouble(SW.SWGet_Name("Slap2Per", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
        //            Slap3From = Convert.ToDouble(SW.SWGet_Name("Slap3From", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
        //            Slap3To = Convert.ToDouble(SW.SWGet_Name("Slap3To", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
        //            Slap3Per = Convert.ToDouble(SW.SWGet_Name("Slap3Per", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
        //        }

        //        if (TotalIncomes <= Exemption)
        //        {
        //            TxtTaxOnTotalIncome.Text = "0.00";
        //        }
        //        else if (TotalIncomes >= Slap1From && TotalIncomes <= Slap1To)
        //        {
        //            TxtTaxOnTotalIncome.Text = ((TotalIncomes - Exemption) * Slap1Per / 100.00).ToString();
        //        }
        //        else if (TotalIncomes >= Slap2From && TotalIncomes <= Slap2To)
        //        {
        //            Double Slap2Amount = TotalIncomes - Slap1To;
        //            Double Slap1Amount = TotalIncomes - Exemption - Slap2Amount;
        //            TxtTaxOnTotalIncome.Text = ((Slap2Amount * Slap2Per / 100.00) + (Slap1Amount * Slap1Per / 100.00)).ToString();
        //        }
        //        else
        //        {
        //            Double Slap3Amount = TotalIncomes - Slap2To;
        //            Double Slap2Amount = TotalIncomes - Slap1To - Slap3Amount;
        //            Double Slap1Amount = TotalIncomes - Exemption - Slap2Amount - Slap3Amount;
        //            TxtTaxOnTotalIncome.Text = ((Slap3Amount * Slap3Per / 100.00) + (Slap2Amount * Slap2Per / 100.00) + (Slap1Amount * Slap1Per / 100.00)).ToString();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //public void Calculation()
        //{
        //    try
        //    {
        //        digit();
        //        Double Rendpaid = 0.00, Income = 0.00, Bonus = 0.00, DA = 0.00, OT = 0.00, TotalEarning = 0.00, HRA = 0.00, Conveyance = 0.00,
        //            Medical = 0.00, TotalDeduction10 = 0.00, TaxOnEmployment = 0.00, TotalDeduction16 = 0.00, GrossTotalIncome = 0.00,
        //            TotalDeduction80 = 0.00, TotalIncome = 0.00, TaxOnTotalIncome = 0.00, ED = 0.00, NetTaxPayable = 0.00;
        //        Rendpaid = Convert.ToDouble(TxtRentPaid.Text);
        //        Income = Convert.ToDouble(TxtIncome.Text);
        //        Bonus = Convert.ToDouble(TxtBonus.Text);
        //        DA = Convert.ToDouble(TxtDA.Text);
        //        OT = Convert.ToDouble(TxtOTWages.Text);
        //        TotalEarning = Convert.ToDouble(TxtTotalEarning.Text);
        //        HRA = Convert.ToDouble(TxtHRA.Text);
        //        Conveyance = Convert.ToDouble(TxtConveyance.Text);
        //        Medical = Convert.ToDouble(TxtMedical.Text);
        //        TotalDeduction10 = Convert.ToDouble(TxtTotalDeduction10.Text);
        //        TaxOnEmployment = Convert.ToDouble(TxtTaxOnEmployment.Text);
        //        TotalDeduction16 = Convert.ToDouble(TxtTotalDeduction16.Text);
        //        GrossTotalIncome = Convert.ToDouble(TxtGrossTotalIncome.Text);
        //        TotalDeduction80 = Convert.ToDouble(TxtTotalDeduction80.Text);
        //        TotalIncome = Convert.ToDouble(TxtTotalIncome.Text);
        //        TaxOnTotalIncome = Convert.ToDouble(TxtTaxOnTotalIncome.Text);
        //        ED = Convert.ToDouble(TxtED.Text);
        //        NetTaxPayable = Convert.ToDouble(TxtNetTaxPayable.Text);
        //        HRACalculation();
        //        HRA = Convert.ToDouble(TxtHRA.Text);

        //        TotalEarning = Income + Bonus + DA + OT;
        //        TotalDeduction10 = HRA + Conveyance + Medical;
        //        TotalDeduction16 = TaxOnEmployment;
        //        GrossTotalIncome = TotalEarning - (TotalDeduction10 + TotalDeduction16);
        //        TotalIncome = GrossTotalIncome - TotalDeduction80;
        //        TaxOnToalIncomeCalculation(TotalIncome);
        //        TaxOnTotalIncome = Convert.ToDouble(TxtTaxOnTotalIncome.Text);
        //        ED = TaxOnTotalIncome * (3 / 100.00);
        //        NetTaxPayable = TaxOnTotalIncome + ED;

        //        TxtTotalEarning.Text = TotalEarning.ToString();
        //        TxtTotalDeduction10.Text = TotalDeduction10.ToString();
        //        TxtTotalDeduction16.Text = TotalDeduction16.ToString();
        //        TxtTotalDeduction80.Text = TotalDeduction80.ToString();
        //        TxtGrossTotalIncome.Text = GrossTotalIncome.ToString();
        //        TxtTotalIncome.Text = TotalIncome.ToString();
        //        TxtED.Text = ED.ToString();
        //        TxtNetTaxPayable.Text = NetTaxPayable.ToString();
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtRentPaid_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtRentPaid.Text != "")
        //        {
        //            Calculation();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtIncome_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtIncome.Text != "")
        //        {
        //            Calculation();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtBonus_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtBonus.Text != "")
        //        {
        //            Calculation();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtDA_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtDA.Text != "")
        //        {
        //            Calculation();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtOTWages_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtOTWages.Text != "")
        //        {
        //            Calculation();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtHRA_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtHRA.Text != "")
        //        {
        //            Calculation();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtConveyance_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtConveyance.Text != "")
        //        {
        //            Calculation();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtMedical_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtMedical.Text != "")
        //        {
        //            Calculation();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtTaxOnEmployment_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtTaxOnEmployment.Text != "")
        //        {
        //            Calculation();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtTotalDeduction80_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtTotalDeduction80.Text != "")
        //        {
        //            Calculation();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtRentPaid_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        SW.SWNumeric(TxtRentPaid.Text, e);
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void LblClose_Click(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        GrpHRA.Visible = false;
        //        GrpHRA.SendToBack();
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void BtnCheck_Click(object sender, EventArgs e)
        {
            try
            {
                //GrpHRA.Visible = true;
                //GrpHRA.BringToFront();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnReport_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtEmployeeCode.Text == "")
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    string qry1 = "USPS_EmployeeIncomeTaxRPT '" + MdlAuto.StrAccYear + "'";
                    SqlCommand cmd = new SqlCommand(qry1, con);
                    cmd.ExecuteNonQuery();
                    con.Close();

                    Excel.Application xlApp;
                    Excel.Workbook xlWorkBook;
                    Excel.Worksheet xlWorkSheet;
                    Excel.Worksheet xlWorkSheet1;
                    Excel.Range xlRange;

                    object misValue = System.Reflection.Missing.Value;

                    xlApp = new Excel.Application();
                    xlWorkBook = xlApp.Workbooks.Add(misValue);
                    xlWorkSheet = (Excel.Worksheet)xlWorkBook.Worksheets.get_Item(1);
                    xlWorkSheet.Name = "TAX";

                    xlApp.Columns.ColumnWidth = 15;

                    System.Data.DataTable DtData = new System.Data.DataTable();
                    System.Data.DataTable dt = new System.Data.DataTable();

                    System.Data.DataTable dt3 = new System.Data.DataTable();
                    DtData = BL.SelectEmployeeIncomTax("", "", "BtnReport1");

                    //cmd = new SqlCommand("Select * From Tbl_EmployeeIncomeTaxRPT Where TotalTax>0", con);
                    //DtData.Load(cmd.ExecuteReader());
                    con.Close();
                    dt = DtData;

                    xlWorkSheet.Columns[4].ColumnWidth = 12;
                    xlWorkSheet.get_Range("A4", "AT4").Font.Bold = true;
                    xlWorkSheet.get_Range("A4", "AT4").Font.Size = 12;
                    xlWorkSheet.get_Range("A5", "AT1048576").Font.Size = 11;
                    xlWorkSheet.get_Range("A4", "AT4").HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                    xlWorkSheet.get_Range("A4", "AT4").Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.YellowGreen);
                    xlWorkSheet.get_Range("A5", "AT1048576").Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Brown);
                    xlWorkSheet.get_Range("AD4", "AD" + (DtData.Rows.Count + 4) + "").Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red);
                    xlWorkSheet.get_Range("AD4", "AD" + (DtData.Rows.Count + 4) + "").Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Black);
                    xlWorkSheet.get_Range("AQ4", "AQ" + (DtData.Rows.Count + 4) + "").Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red);
                    xlWorkSheet.get_Range("AQ4", "AQ" + (DtData.Rows.Count + 4) + "").Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Black);

                    xlWorkSheet.Columns[2].ColumnWidth = 20;
                    xlWorkSheet.get_Range("A2", "AT2").Font.Bold = true;
                    xlWorkSheet.get_Range("A2", "AT2").Font.Size = 20;
                    xlWorkSheet.get_Range("A2", "AT2").HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                    xlWorkSheet.get_Range("A2:AT2", Type.Missing).Merge(Type.Missing);
                    xlApp.Cells[2, 1] = "Salary Delails - " + MdlAuto.StrAccYear;
                    xlWorkSheet.Columns.AutoFit();
                    xlRange = xlWorkSheet.get_Range("A4", "AT" + (DtData.Rows.Count + 4) + "");
                    //xlRange.BorderAround(Excel.XlLineStyle.xlContinuous, Excel.XlBorderWeight.xlMedium, Excel.XlColorIndex.xlColorIndexAutomatic, Excel.XlColorIndex.xlColorIndexAutomatic);
                    xlRange.Borders.Color = System.Drawing.Color.Black.ToArgb();

                    xlWorkSheet.Application.ActiveWindow.SplitRow = 1;
                    xlWorkSheet.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet.Application.ActiveWindow.SplitRow = 2;
                    xlWorkSheet.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet.Application.ActiveWindow.SplitRow = 3;
                    xlWorkSheet.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet.Application.ActiveWindow.SplitRow = 4;
                    xlWorkSheet.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet.Application.ActiveWindow.SplitColumn = 1;
                    xlWorkSheet.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet.Application.ActiveWindow.SplitColumn = 2;
                    xlWorkSheet.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet.Application.ActiveWindow.SplitColumn = 3;
                    xlWorkSheet.Application.ActiveWindow.FreezePanes = true;

                    for (int k = 2; k - 1 < dt.Columns.Count + 1; k++)
                    {
                        if (k == 2)
                        {
                            xlWorkSheet.Cells[4, k - 1] = "SL.NO";
                        }
                        else
                        {
                            xlWorkSheet.Cells[4, k - 1] = dt.Columns[k - 2].ColumnName;
                        }
                    }

                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        for (int j = 0; j < dt.Columns.Count; j++)
                        {
                            if (j == 0)
                            {
                                xlWorkSheet.Cells[i + 5, j + 1] = i + 1;
                            }
                            else
                            {
                                xlWorkSheet.Cells[i + 5, j + 1] = dt.Rows[i][dt.Columns[j].ColumnName].ToString();
                            }
                        }
                    }

                    xlWorkSheet1 = (Excel.Worksheet)xlWorkBook.Worksheets.get_Item(2);
                    xlWorkSheet1.Name = "NIL";

                    xlApp.Columns.ColumnWidth = 15;

                    System.Data.DataTable DtData1 = new System.Data.DataTable();
                    System.Data.DataTable dt1 = new System.Data.DataTable();
                    System.Data.DataTable dt2 = new System.Data.DataTable();

                    DtData1 = BL.SelectEmployeeIncomTax("", "", "BtnReport2");
                    //cmd = new SqlCommand("Select EmployeeName,Salary,Bonus,OT,LossOfPay,NetSalary,HRA,Conveyance,Medical,PT,DeductionOnUSVIA,TotalIncome,'NIL' TotalTax From Tbl_EmployeeIncomeTaxRPT Where TotalTax=0", con);
                    //DtData1.Load(cmd.ExecuteReader());
                    //con.Close();
                    dt1 = DtData1;

                    xlWorkSheet1.Columns[4].ColumnWidth = 12;
                    xlWorkSheet1.get_Range("A4", "N4").Font.Bold = true;
                    xlWorkSheet1.get_Range("A4", "N4").Font.Size = 12;
                    xlWorkSheet1.get_Range("A5", "N1048576").Font.Size = 11;
                    xlWorkSheet1.get_Range("A4", "N4").HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                    xlWorkSheet1.get_Range("A4", "N4").Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.YellowGreen);
                    xlWorkSheet1.get_Range("A5", "N1048576").Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Brown);

                    xlWorkSheet1.Columns[2].ColumnWidth = 20;
                    xlWorkSheet1.get_Range("A2", "N2").Font.Bold = true;
                    xlWorkSheet1.get_Range("A2", "N2").Font.Size = 20;
                    xlWorkSheet1.get_Range("A2", "N2").HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                    xlWorkSheet1.get_Range("A2:N2", Type.Missing).Merge(Type.Missing);
                    xlWorkSheet1.Cells[2, 1] = "Salary Delails - " + MdlAuto.StrAccYear;
                    xlWorkSheet1.Columns.AutoFit();
                    xlRange = xlWorkSheet1.get_Range("A4", "N" + (DtData1.Rows.Count + 4) + "");
                    //xlRange.BorderAround(Excel.XlLineStyle.xlContinuous, Excel.XlBorderWeight.xlMedium, Excel.XlColorIndex.xlColorIndexAutomatic, Excel.XlColorIndex.xlColorIndexAutomatic);
                    xlRange.Borders.Color = System.Drawing.Color.Black.ToArgb();

                    xlWorkSheet1.Application.ActiveWindow.SplitRow = 1;
                    xlWorkSheet1.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet1.Application.ActiveWindow.SplitRow = 2;
                    xlWorkSheet1.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet1.Application.ActiveWindow.SplitRow = 3;
                    xlWorkSheet1.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet1.Application.ActiveWindow.SplitRow = 4;
                    xlWorkSheet1.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet1.Application.ActiveWindow.SplitColumn = 1;
                    xlWorkSheet1.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet1.Application.ActiveWindow.SplitColumn = 2;
                    xlWorkSheet1.Application.ActiveWindow.FreezePanes = true;
                    xlWorkSheet1.Application.ActiveWindow.SplitColumn = 3;
                    xlWorkSheet1.Application.ActiveWindow.FreezePanes = true;

                    for (int k = 2; k - 1 < dt1.Columns.Count + 2; k++)
                    {
                        if (k == 2)
                        {
                            xlWorkSheet1.Cells[4, k - 1] = "SL.NO";
                        }
                        else
                        {
                            xlWorkSheet1.Cells[4, k - 1] = dt1.Columns[k - 3].ColumnName;
                        }
                    }

                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        for (int j = 0; j < dt1.Columns.Count + 1; j++)
                        {
                            if (j == 0)
                            {
                                xlWorkSheet1.Cells[i + 5, j + 1] = i + 1;
                            }
                            else
                            {
                                xlWorkSheet1.Cells[i + 5, j + 1] = dt1.Rows[i][dt1.Columns[j - 1].ColumnName].ToString();
                            }
                        }
                    }

                    xlWorkSheet.Columns.AutoFit();
                    xlWorkSheet1.Columns.AutoFit();
                    //xlWorkBook.SaveAs("Salary Details " + MdlAuto.StrAccYear + ".xls", Excel.XlFileFormat.xlWorkbookNormal, misValue, misValue, misValue, misValue, Excel.XlSaveAsAccessMode.xlExclusive, misValue, misValue, misValue, misValue, misValue);
                    xlWorkBook.Close(true, misValue, misValue);
                    xlApp.Quit();
                }
                else
                {
                    String strFormula = "";
                    strFormula = ("({Tbl_EmployeeIncomeTaxHt.EmployeeCode} = '") + TxtEmployeeCode.Text + "')";
                    strFormula = strFormula + " and ({Tbl_EmployeeIncomeTaxHt.AccountingYear}='" + MdlAuto.StrAccYear + "')";
                    FrmRptView frmreport1 = new FrmRptView("Reports\\EmployeeIncomeTax.rpt", strFormula, "Bt", "", "", 0, "");
                    frmreport1.Show();
                    //strFormula = "";
                    //strFormula = ("({Tbl_SalaryProcess.EmployeeCode} = '") + TxtEmployeeCode.Text + "')";
                    ////strFormula = strFormula + " and ({ViwPFEmpMaster.PFYear}=" + TxtYear.Text + ")";
                    //FrmRptView frmreport2 = new FrmRptView("Reports\\ActualEarning.rpt", strFormula, "Bt", "", "", 0, "");
                    //frmreport2.Show();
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

        private void CobHouse_TextChanged(object sender, EventArgs e)
        {
           
            if (CobHouse.Text == "Yes")
            { 
                TxtAmount1.Visible = true;
                TxtProAmount1.Visible = true;
                //LblAmount.Visible = true;
                label1.Visible = true;
                label22.Visible = true;
                Lbl_check();            
                CobHouse.Text = "Yes";
                }
            

            else if (CobHouse.Text == "No")
            {
                TxtAmount1.Visible = false;
                TxtProAmount1.Visible = false;
                // LblAmount.Visible = false;
                label1.Visible = false;
                label22.Visible = false;
                Lbl_check();
               
            }
        }

        private void CobInterest_TextChanged(object sender, EventArgs e)
        {
           
            if (CobInterest.Text == "Yes")
            { 
                TxtAmount2.Visible = true;
                TxtProAmount2.Visible = true;
                //LblAmount.Visible = true;
                label2.Visible = true;
                label23.Visible = true;
                Lbl_check();
            }
            
            else if (CobHouse.Text == "No")
            {
               
                TxtAmount2.Visible = false;
                TxtProAmount2.Visible = false;
                //LblAmount.Visible = false;
                label2.Visible = false;
                label23.Visible = false;
                Lbl_check();

            }
        }

        private void CobOther_TextChanged(object sender, EventArgs e)
        {
           
            if (CobOther.Text == "Yes")
            { 
                TxtAmount3.Visible = true;
                TxtProAmount3.Visible = true;
               // LblAmount.Visible = true;
                label3.Visible = true;
                label24.Visible = true;
                Lbl_check();
            }
           
            else if (CobHouse.Text == "No")
            {
               
                TxtAmount3.Visible = false;
                TxtProAmount3.Visible = false;
                //LblAmount.Visible = false;
                label3.Visible = false;
                label24.Visible = false;
                Lbl_check();
            }
        }

        private void Lbl_check()
        {
            if (CobHouse.Text == "Yes" || CobInterest.Text == "Yes" || CobOther.Text == "Yes")
            {
               
                LblAmount.Visible = true;
                LblproAmount.Visible = true;
                TxtAmount1.Focus();
                TxtAmount2.Focus();
                TxtAmount3.Focus();
                TxtProAmount1.Focus();
                TxtProAmount2.Focus();
                TxtProAmount3.Focus();
            }
            else
            {
                LblAmount.Visible = false;
                LblproAmount.Visible = false;
            }
        }

        private void TxtSEmpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EmployeeIT");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeIT");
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

        private void TxtSEmpCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmpCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSEmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    Callsearch("EmployeeIT");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeIT");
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

        private void TxtSEmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EmployeeIT");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeIT");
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

        private void TxtSEmpCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdSEmpITPlan.Rows.Clear();
                dt = BL.SelectOTEstimation(TxtSEmpCode.Text,"", "SelectHd");
               // GrdSEmpITPlan.Rows.Clear();
                if (dt.Rows.Count > 0)
                {
                    //for (int i = 0; i < dt.Rows.Count; i++)
                    //{
                    //    GrdSEmpITPlan.Rows.Add();

                    //    GrdSEmpITPlan.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
                    //    GrdSEmpITPlan.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
                    //}
                    GrdSEmpITPlan.AutoGenerateColumns = false;
                    GrdSEmpITPlan.DataSource = dt;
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

        private void CobIncome_TextChanged(object sender, EventArgs e)
        {
            if (CobIncome.Text == "Yes")
            {
                TxtAmount4.Visible = true;
                //LblAmount1.Visible = true;
                label9.Visible = true;
                Lbl_check1();
                TxtAmount4.Focus();

            }
            else if (CobIncome.Text == "No")
            {
                TxtAmount4.Visible = false;
                //LblAmount1.Visible = true;
                label9.Visible = false;
                CobIncome.Text = "No";
                Lbl_check1();
            }
        }

        private void CobProfessional_TextChanged(object sender, EventArgs e)
        {
            if (CobProfessional.Text == "Yes")
            {
                TxtAmount5.Visible = true;
                //LblAmount1.Visible = true;
                label10.Visible = true;
                Lbl_check1();
                TxtAmount5.Focus();
            }
            else if (CobProfessional.Text == "No")
            {
                
                TxtAmount5.Visible = false;
                //LblAmount1.Visible = true;
                label10.Visible = false;
                Lbl_check1();
            }
        }

        private void CobProvidend_TextChanged(object sender, EventArgs e)
        {
            if (CobProvidend.Text == "Yes")
            {
               
                TxtAmount6.Visible = true;
                //LblAmount1.Visible = true;
                label11.Visible = true;
                Lbl_check1();
                TxtAmount6.Focus();
            }
            else if (CobProvidend.Text == "No")
            {
                
                TxtAmount6.Visible = false;
                //LblAmount1.Visible = true;
                label11.Visible = false;
                Lbl_check1();
            }
        }

        private void CobTax_TextChanged(object sender, EventArgs e)
        {
            if (CobTax.Text == "Yes")
            {
               
                TxtAmount7.Visible = true;
                //LblAmount1.Visible = true;
                label12.Visible = true;
                Lbl_check1();
            }
            else if (CobTax.Text == "No")
            {
               
                TxtAmount7.Visible = false;
                //LblAmount1.Visible = true;
                label12.Visible = false;
                Lbl_check1();
                TxtAmount7.Focus();
            }
        }

        private void Lbl_check1()
        {
            if (CobIncome.Text == "Yes" || CobProfessional.Text == "Yes" || CobProvidend.Text == "Yes" || CobTax.Text=="Yes")
            {
                LblAmount1.Visible = true;
            }
            else
            {
                LblAmount1.Visible = false;
            }
        }

        private void TxtAmount1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtAmount1.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmount2_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtAmount2.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmount3_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtAmount3.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmount4_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtAmount4.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmount5_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtAmount5.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmount6_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtAmount6.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAmount7_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtAmount7.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSEmpITPlan_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSEmpITPlan.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSEmpITPlan.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Accounts", "IT Planning");
                        //FrmOTEstimation_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtEmployeeCode.Text = Convert.ToString(GrdSEmpITPlan.CurrentRow.Cells[0].Value);
                        TxtEmployeeName.Text = Convert.ToString(GrdSEmpITPlan.CurrentRow.Cells[1].Value);
                        DisplayDtTable1("DeductionDt");
                        DisplayDtTable2("InvestmentDt");
                        DisplayHeaderTable(Convert.ToString(GrdSEmpITPlan.CurrentRow.Cells[0].Value), "SelectHd");
                        TblEmpITDet.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        if (MdlAuto.StrUpate == "0")
                        {
                            BtnSubmit.Enabled = false;
                        }
                        else
                        {
                            BtnSubmit.Enabled = true;
                        }

                    }
                    else if (GrdSEmpITPlan.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Accounts", "IT Planning");
                        //FrmOTEstimation_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            //DataTable DeleteDtData = new DataTable();
                            dt = BL.SelectEmployeeITDetails(Convert.ToString(GrdSEmpITPlan.CurrentRow.Cells[0].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(dt);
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
                            FillDeduction();
                            FillInvestment();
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

        private void GrdDeduction_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDeduction);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInvestment_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdInvestment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                GrdCalculation1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInvestment_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                GrdCalculation2();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnAdd_Click(object sender, EventArgs e)
        {
            dt = BL.SelectEmployeeITDetails("", "InsertDeduction");
            PnlDeduction.BringToFront();
            PnlDeduction.Visible = true;
            GrdEnterDeduction.Visible = true;
            FillEnterDeduction();
        }

        private void btnCostCancel_Click(object sender, EventArgs e)
        {          
            PnlDeduction.Visible = false;
        }

        private void btnCostOk_Click(object sender, EventArgs e)
        {
            System.Data.DataTable DataAllocate3 = new System.Data.DataTable();
            System.Data.DataTable Data2 = new System.Data.DataTable();
            System.Data.DataTable DataAllocate2 = new System.Data.DataTable();
            DataRow Datarow2 = null;
           
            Data2.Columns.Add(new DataColumn("Deduction", typeof(String)));
            
            Data2.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdEnterDeduction.Rows.Count-1; i++)
            {
                Datarow2 = Data2.NewRow();

                Datarow2["Deduction"] = GrdEnterDeduction.Rows[i].Cells[0].Value;
               
                Datarow2["SlNo"] = i + 1;
                Data2.Rows.Add(Datarow2);
                DataAllocate2 = Data2;
            }



            dt = BL.EnterEmployeeITDetails("InsertDeduction", DataAllocate2, DataAllocate3);
            PnlDeduction.Visible = false;
            FillDeduction();
            
        }

        private void GrdEnterDeduction_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEnterDeduction);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnAdd2_Click(object sender, EventArgs e)
        {
           
            PnlEnterInvestment.BringToFront();
            PnlEnterInvestment.Visible = true;
            GrdEnterInvestment.Visible = true;
            FillEnterInvestment();
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            System.Data.DataTable DataAllocate2 = new System.Data.DataTable();
            System.Data.DataTable Data3 = new System.Data.DataTable();
            System.Data.DataTable DataAllocate3 = new System.Data.DataTable();
            DataRow Datarow3 = null;
            Data3.Columns.Add(new DataColumn("Investment", typeof(String)));

            Data3.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdEnterInvestment.Rows.Count - 1; i++)
            {
                Datarow3 = Data3.NewRow();

                Datarow3["Investment"] = GrdEnterInvestment.Rows[i].Cells[0].Value;

                Datarow3["SlNo"] = i + 1;
                Data3.Rows.Add(Datarow3);
                DataAllocate3 = Data3;

                dt = BL.EnterEmployeeITDetails("InsertInvestment", DataAllocate2, DataAllocate3);
                PnlEnterInvestment.Visible = false;
                FillInvestment();
            }
            
        }

        private void BtnCancel2_Click(object sender, EventArgs e)
        {
            try
            {
                PnlEnterInvestment.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEnterInvestment_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

            try
            {
                SW.SWRowHeaderNo(GrdEnterInvestment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmEmployeeITDetails_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Accounts", "IT Planning");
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

        private void FrmEmployeeITDetails_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Employee IncomeTax", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Employee IncomeTax", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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

        private void FrmEmployeeITDetails_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmEmployeeITDetails_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWRowHeaderNo(GrdDeduction);
                SW.SWGridColor(GrdDeduction);
                SW.SWRowHeaderNo(GrdEnterDeduction);
                SW.SWGridColor(GrdEnterDeduction);
                SW.SWRowHeaderNo(GrdInvestment);
                SW.SWGridColor(GrdInvestment);
                SW.SWRowHeaderNo(GrdEnterInvestment);
                SW.SWGridColor(GrdEnterInvestment);
                SW.SWRowHeaderNo(GrdSEmpITPlan);
                SW.SWGridColor(GrdSEmpITPlan);
                SW.SetFunctionalrights("Accounts", "IT Planning");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                if (MdlAuto.StrAdd == "0")
                {
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    BtnSubmit.Enabled = true;
                }

                TxtAccountingYear.Text = MdlAuto.StrAccYear;
                LblAmount.Visible = false;
                TxtAmount1.Visible = false;
                TxtAmount2.Visible = false;
                TxtAmount3.Visible = false;
                label1.Visible = false;
                label2.Visible = false;
                label3.Visible = false;
                label9.Visible = false;
                label10.Visible = false;
                label11.Visible = false;
                label12.Visible = false;
                TxtAmount4.Visible = false;
                TxtAmount5.Visible = false;
                TxtAmount6.Visible = false;
                TxtAmount7.Visible = false;
                LblAmount1.Visible = false;
                TxtProAmount1.Visible = false;
                TxtProAmount2.Visible = false;
                TxtProAmount3.Visible = false;
                label22.Visible = false;
                label23.Visible = false;
                label24.Visible = false;
                GrdEnterDeduction.Visible = false;
                LblproAmount.Visible = false;
                //FillGrid();
                FillEnterDeduction();
                FillEnterInvestment();
                FillDeduction();
                FillInvestment();
                TxtEmployeeCode.Focus();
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

        private void CodeGen()
        {
            TxtAmount1.Text ="0.00";
            TxtAmount2.Text = "0.00";
            TxtAmount3.Text = "0.00";
            TxtAmount4.Text = "0.00";
            TxtAmount5.Text = "0.00";
            TxtAmount6.Text = "0.00";
            TxtAmount7.Text = "0.00";
            TxtProAmount1.Text = "0.00";
            TxtProAmount2.Text = "0.00";
            TxtProAmount3.Text = "0.00";
            CobApplicable.Text = "No";
        }

        private void TxtEmployeeCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtEmployeeCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_EmployeeITPlanningHd", "EmployeeCode", TxtEmployeeCode.Text) == false)
                        {
                            TxtEmployeeCode.Text = "";
                            TxtEmployeeCode.Focus();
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

        private void GrdDeduction_RowsAdded_1(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDeduction);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInvestment_RowsAdded_1(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdInvestment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

        private void GrdDeduction_Validated(object sender, EventArgs e)
        {
            try
            {
                GrdCalculation1();
                GrdCalculation2();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInvestment_Validated(object sender, EventArgs e)
        {
            try
            {
                GrdCalculation3();
                GrdCalculation4();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CobApplicable_TextChanged(object sender, EventArgs e)
        {
            if (CobApplicable.Text == "Yes")
            {
                CobIncome.Text = CobProfessional.Text = CobProvidend.Text = CobTax.Text = "Yes";
            }
            else if (CobApplicable.Text == "No")
            {
                CobIncome.Text = CobProfessional.Text = CobProvidend.Text = CobTax.Text = "No";
            }
        }

        private void TxtProAmount1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtProAmount1.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProAmount2_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtProAmount2.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProAmount3_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtProAmount3.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                GrdCalculation1();
                GrdCalculation2();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                GrdCalculation1();
                GrdCalculation2();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInvestment_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                GrdCalculation3();
                GrdCalculation4();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInvestment_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                GrdCalculation3();
                GrdCalculation4();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEnterDeduction_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdEnterDeduction);
            }
           
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdEnterDeduction.Rows.Insert(GrdEnterDeduction.CurrentRow.Index, DataGrid);
            }
        }

        private void GrdEnterInvestment_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdEnterInvestment);
            }

            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdEnterInvestment.Rows.Insert(GrdEnterInvestment.CurrentRow.Index, DataGrid);
            }
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TblEmpITDet, e);
            base.OnKeyDown(e);

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEmpCode.Clear();
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblEmpITDet_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblEmpITDet.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";                       
                        SW.SWCntrlsClear(this);
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtEmployeeCode, TxtEmployeeName);
                        CodeGen();
                    }
                    BtnSubmit.Text = "&Submit";
                }
                else if (TblEmpITDet.SelectedTab.Text == "Edit")
                {
                    //SW.SetFunctionalrights("Accounts", "Payroll System JV");
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //SW.SetFunctionalrights("Accounts", "Payroll System JV");
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);                       
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtEmployeeCode, TxtEmployeeName);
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
    }
}