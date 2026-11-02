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
    public partial class FrmEmployeeIncomeTax : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        System.Data.DataTable dt = new System.Data.DataTable();

        public FrmEmployeeIncomeTax()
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

        private void FrmEmployeeIncomeTax_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdDeduction80);
                SW.SWRowHeaderNo(GrdDeduction80);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtAccountingYear.Text = MdlAuto.StrAccYear;
                GrpHRA.Visible = false;
                GrpHRA.SendToBack();
                TxtEmployeeCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmEmployeeIncomeTax_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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

        private void FrmEmployeeIncomeTax_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmEmployeeIncomeTax_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Employee IncomeTax", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Employee IncomeTax", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        public void digit()
        {
            try
            {
                if (TxtRentPaid.Text == "") TxtRentPaid.Text = "0.00";
                if (TxtIncome.Text == "") TxtIncome.Text = "0.00";
                if (TxtBonus.Text == "") TxtBonus.Text = "0.00";
                if (TxtDA.Text == "") TxtDA.Text = "0.00";
                if (TxtOTWages.Text == "") TxtOTWages.Text = "0.00";
                if (TxtTotalEarning.Text == "") TxtTotalEarning.Text = "0.00";
                if (TxtHRA.Text == "") TxtHRA.Text = "0.00";
                if (TxtConveyance.Text == "") TxtConveyance.Text = "0.00";
                if (TxtMedical.Text == "") TxtMedical.Text = "0.00";
                if (TxtTotalDeduction10.Text == "") TxtTotalDeduction10.Text = "0.00";
                if (TxtTaxOnEmployment.Text == "") TxtTaxOnEmployment.Text = "0.00";
                if (TxtTotalDeduction16.Text == "") TxtTotalDeduction16.Text = "0.00";
                if (TxtGrossTotalIncome.Text == "") TxtGrossTotalIncome.Text = "0.00";
                if (TxtTotalDeduction80.Text == "") TxtTotalDeduction80.Text = "0.00";
                if (TxtTotalIncome.Text == "") TxtTotalIncome.Text = "0.00";
                if (TxtTaxOnTotalIncome.Text == "") TxtTaxOnTotalIncome.Text = "0.00";
                if (TxtED.Text == "") TxtED.Text = "0.00";
                if (TxtNetTaxPayable.Text == "") TxtNetTaxPayable.Text = "0.00";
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
                    SW.SWCntrlsClear(this);
                    GrdDeduction80.Rows.Clear();
                    TxtAccountingYear.Text = MdlAuto.StrAccYear;
                    StrAction = "Save";
                    GrpHRA.Visible = false;
                    GrpHRA.SendToBack();
                    TxtEmployeeCode.Focus();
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
                Data.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
                Data.Columns.Add(new DataColumn("AccountingYear", typeof(String)));
                Data.Columns.Add(new DataColumn("Description", typeof(String)));
                Data.Columns.Add(new DataColumn("Amount", typeof(Double)));
                Data.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 0; i < GrdDeduction80.Rows.Count - 1; i++)
                {
                    Datarow = Data.NewRow();
                    Datarow["EmployeeCode"] = TxtEmployeeCode.Text;
                    Datarow["AccountingYear"] = TxtAccountingYear.Text;
                    Datarow["Description"] = GrdDeduction80.Rows[i].Cells[0].Value;
                    Datarow["Amount"] = GrdDeduction80.Rows[i].Cells[1].Value;
                    Datarow["SlNo"] = i + 1;
                    Data.Rows.Add(Datarow);
                    DataAllocate = Data;
                }
                digit();

                dt = BL.EmployeeIncomTax(TxtEmployeeCode.Text, TxtAccountingYear.Text, TxtRentPaid.Text, TxtIncome.Text, TxtBonus.Text, TxtDA.Text,
                    TxtOTWages.Text, TxtTotalEarning.Text, TxtHRA.Text, TxtConveyance.Text, TxtMedical.Text, TxtTotalDeduction10.Text,
                    TxtTaxOnEmployment.Text, TxtTotalDeduction16.Text, TxtGrossTotalIncome.Text, TxtTotalDeduction80.Text, TxtTotalIncome.Text,
                    TxtTaxOnTotalIncome.Text, TxtED.Text, TxtNetTaxPayable.Text, SWOT_MFG.MdlAuto.StrUserName,
                    (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DataAllocate, Type);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                    ReportDocument cryRpt;
                    SW.Readinifile();
                    String PathLocation = String.Format("{0}\\EmployeeIncomeTax\\", Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath));
                    String reportPath = String.Format("{0}\\Reports\\EmployeeIncomeTax.rpt", Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath));
                    cryRpt = new ReportDocument();
                    cryRpt.Load(reportPath);
                    cryRpt.DataDefinition.FormulaFields[0].Text = "'" + SW.strCompanyName + "' ";

                    String strFormula = ("({Tbl_EmployeeIncomeTaxHt.AccountingYear} = '") + TxtAccountingYear.Text + "')";
                    strFormula = strFormula + (" and ({Tbl_EmployeeIncomeTaxHt.EmployeeCode} = '") + TxtEmployeeCode.Text + "')";

                    ExportOptions CrExportOptions;
                    DiskFileDestinationOptions CrDiskFileDestinationOptions = new DiskFileDestinationOptions();
                    PdfRtfWordFormatOptions CrFormatTypeOptions = new PdfRtfWordFormatOptions();
                    CrDiskFileDestinationOptions.DiskFileName = PathLocation + "" + TxtEmployeeCode.Text + "_" + TxtAccountingYear.Text + ".pdf";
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
                    cryRpt.Refresh();
                    cryRpt.RecordSelectionFormula = strFormula;
                    cryRpt.Export();
                    //cryRpt.PrintToPrinter(1, true, 0, 0);
                    cryRpt.Close();

                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    string qry1 = "USPI_MailEmployeeIncomeTax '" + TxtAccountingYear.Text + "','" + TxtEmployeeCode.Text + "','" + PathLocation + "'";
                    SqlCommand cmd = new SqlCommand(qry1, con);
                    SqlDataReader dr = cmd.ExecuteReader();
                    con.Close();

                    SW.SWCntrlsClear(this);
                    GrdDeduction80.Rows.Clear();
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtAccountingYear.Text = MdlAuto.StrAccYear;
                    GrpHRA.Visible = false;
                    GrpHRA.SendToBack();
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
                        SW.SWComSearch("Select EmployeeCode,EmployeeName From Tbl_EmployeeMaster", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtRentPaid.Focus();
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeIncomeTax");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeIncomeTax");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeIncomeTax");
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

        private void TxtEmployeeCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtEmployeeCode.Text != "")
                {
                    String Temp = "";
                    Temp = SW.SWGetTblFld("EmployeeCode", "Tbl_EmployeeIncomeTaxHt", "EmployeeCode", TxtEmployeeCode.Text, "AccountingYear", TxtAccountingYear.Text, "", "");
                    if (Temp == "")
                    {
                        Double Salary;
                        Salary = Convert.ToDouble(SW.SWGetTblFld("Amount", "Tbl_PayElementMapDt", "EmployeeCode", TxtEmployeeCode.Text, "ElementCode", "SALARY", "", ""));
                        TxtIncome.Text = (Salary * 12).ToString();

                        DataSet DS = new DataSet();
                        DS = BL.GetOT(TxtEmployeeCode.Text, TxtAccountingYear.Text);
                        if (DS.Tables[0].Rows.Count > 0)
                        {
                            TxtOTWages.Text = (Convert.ToDouble(DS.Tables[0].Rows[0][0].ToString())).ToString();
                        }
                        else
                        {
                            TxtOTWages.Text = "0.00";
                        }
                        DS.Tables.Clear();
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, StrAction);
                    }
                    else
                    {
                        System.Data.DataTable Dt = new System.Data.DataTable();
                        Dt = BL.SelectEmployeeIncomTax(TxtEmployeeCode.Text, TxtAccountingYear.Text, "SelectHt");
                        if (Dt.Rows.Count > 0)
                        {
                            TxtRentPaid.Text = Dt.Rows[0]["RentPaid"].ToString();
                            TxtIncome.Text = Dt.Rows[0]["Income"].ToString();
                            TxtBonus.Text = Dt.Rows[0]["Bonus"].ToString();
                            TxtDA.Text = Dt.Rows[0]["DA"].ToString();
                            TxtHRA.Text = Dt.Rows[0]["HRA"].ToString();
                            TxtConveyance.Text = Dt.Rows[0]["Conveyance"].ToString();
                            TxtMedical.Text = Dt.Rows[0]["Medical"].ToString();
                            TxtTaxOnEmployment.Text = Dt.Rows[0]["TaxOnEmployeement"].ToString();
                        }

                        GrdDeduction80.Rows.Clear();
                        System.Data.DataTable Dt1 = new System.Data.DataTable();
                        Dt1 = BL.SelectEmployeeIncomTax(TxtEmployeeCode.Text, TxtAccountingYear.Text, "SelectDt");
                        if (Dt1.Rows.Count > 0)
                        {
                            for (int i = 0; i < Dt1.Rows.Count; i++)
                            {
                                GrdDeduction80.Rows.Add();
                                GrdDeduction80.Rows[i].Cells[0].Value = Dt1.Rows[i]["Description"].ToString();
                                GrdDeduction80.Rows[i].Cells[1].Value = Dt1.Rows[i]["Amount"].ToString();
                            }
                        }

                        Double Amount = 0.00, TotalDeduction80 = 0.00;

                        for (int i = 0; i < GrdDeduction80.RowCount; i++)
                        {
                            Amount = Convert.ToDouble(GrdDeduction80.Rows[i].Cells[1].Value);
                            TotalDeduction80 = TotalDeduction80 + Amount;
                        }
                        TxtTotalDeduction80.Text = TotalDeduction80.ToString();

                        DataSet DS = new DataSet();
                        DS = BL.GetOT(TxtEmployeeCode.Text, TxtAccountingYear.Text);
                        if (DS.Tables[0].Rows.Count > 0)
                        {
                            TxtOTWages.Text = (Convert.ToDouble(DS.Tables[0].Rows[0][0].ToString())).ToString();
                        }
                        else
                        {
                            TxtOTWages.Text = "0.00";
                        }
                        DS.Tables.Clear();
                        StrAction = "Update";
                        SW.SWFormButtonStatus(this, StrAction);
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

        private void GrdDeduction80_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdDeduction80.RowCount > 1)
                {
                    LblDeleteRow.Visible = true;
                }
                else
                {
                    LblDeleteRow.Visible = false;
                }
                LblRowInsert.Visible = true;

                if (Convert.ToString(GrdDeduction80.CurrentRow.Cells[0].Value) == "" || GrdDeduction80.CurrentRow.Cells[0].Value == null)
                {
                    GrdDeduction80.CurrentRow.Cells[1].ReadOnly = true;
                }
                else
                {
                    GrdDeduction80.CurrentRow.Cells[1].ReadOnly = false;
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

        private void GrdDeduction80_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction80_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdDeduction80, 0, 13);
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdDeduction80);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdDeduction80.Rows.Insert(GrdDeduction80.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdDeduction80);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction80_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                Double Amount = 0.00, TotalDeduction80 = 0.00;

                for (int i = 0; i < GrdDeduction80.RowCount; i++)
                {
                    Amount = Convert.ToDouble(GrdDeduction80.Rows[i].Cells[1].Value);
                    TotalDeduction80 = TotalDeduction80 + Amount;
                }
                TxtTotalDeduction80.Text = TotalDeduction80.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction80_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDeduction80);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeduction80_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDeduction80);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void HRACalculation()
        {
            try
            {
                digit();
                Double Rendpaid = Convert.ToDouble(TxtRentPaid.Text), ActualHRA, RentMinus10PerBasic, Salary50PerBasic, Basic;

                DataSet DS = new DataSet();
                DS = BL.GetElement(TxtEmployeeCode.Text, "BASIC SALARY");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    Basic = Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString());
                }
                else
                {
                    Basic = 0.00;
                }
                DS.Tables.Clear();

                DS = BL.GetElement(TxtEmployeeCode.Text, "HRA");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    ActualHRA = Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString()) * 12;
                }
                else
                {
                    ActualHRA = 0.00;
                }
                LblActualHRAAmt.Text = ActualHRA.ToString();
                DS.Tables.Clear();
                DS = BL.GetElement(TxtEmployeeCode.Text, "CA");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtConveyance.Text = (Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString()) * 12).ToString();
                }
                else
                {
                    TxtConveyance.Text = "0.00";
                }
                DS.Tables.Clear();
                DS = BL.GetElement(TxtEmployeeCode.Text, "MA");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtMedical.Text = (Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString()) * 12).ToString();
                }
                else
                {
                    TxtMedical.Text = "0.00";
                }
                DS.Tables.Clear();

                DS = BL.GetElement(TxtEmployeeCode.Text, "PT");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    if ((Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString()) * 12) <= 2190)
                    {
                        TxtTaxOnEmployment.Text = (Convert.ToDouble(DS.Tables[0].Rows[0][1].ToString()) * 12).ToString();
                    }
                    else
                    {
                        TxtTaxOnEmployment.Text = "2190";
                    }
                }
                else
                {
                    TxtTaxOnEmployment.Text = "0.00";
                }
                DS.Tables.Clear();

                RentMinus10PerBasic = (Rendpaid - ((Basic * 10 / 100.00) * 12));
                Salary50PerBasic = (Basic * 50 / 100.00) * 12;
                if (RentMinus10PerBasic < 0)
                {
                    LblRentPaid10PerBasicSalaryAmt.Text = "0";
                }
                else
                {
                    LblRentPaid10PerBasicSalaryAmt.Text = RentMinus10PerBasic.ToString();
                }
                Lbl50OfBasicSalaryAmt.Text = Salary50PerBasic.ToString();
                if (ActualHRA < RentMinus10PerBasic)
                {
                    if (ActualHRA < Salary50PerBasic)
                    {
                        TxtHRA.Text = ActualHRA.ToString();
                    }
                    else
                    {
                        TxtHRA.Text = Salary50PerBasic.ToString();
                    }
                }
                else if (RentMinus10PerBasic > 0)
                {
                    if (RentMinus10PerBasic < Salary50PerBasic)
                    {
                        TxtHRA.Text = RentMinus10PerBasic.ToString();
                    }
                    else
                    {
                        TxtHRA.Text = Salary50PerBasic.ToString();
                    }
                }
                else if (ActualHRA < Salary50PerBasic)
                {
                    TxtHRA.Text = ActualHRA.ToString();
                }
                else
                {
                    TxtHRA.Text = Salary50PerBasic.ToString();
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

        public void TaxOnToalIncomeCalculation(Double TotalIncome)
        {
            try
            {
                digit();
                Double Exemption = 0.00, Slap1From = 0.00, Slap1To = 0.00, Slap1Per = 0.00, Slap2From = 0.00,
                    Slap2To = 0.00, Slap2Per = 0.00, Slap3From = 0.00, Slap3To = 0.00, Slap3Per = 0.00, TotalIncomes = TotalIncome;
                if (TxtAccountingYear.Text != "")
                {
                    Exemption = Convert.ToDouble(SW.SWGet_Name("Exemption", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
                    Slap1From = Convert.ToDouble(SW.SWGet_Name("Slap1From", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
                    Slap1To = Convert.ToDouble(SW.SWGet_Name("Slap1To", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
                    Slap1Per = Convert.ToDouble(SW.SWGet_Name("Slap1Per", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
                    Slap2From = Convert.ToDouble(SW.SWGet_Name("Slap2From", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
                    Slap2To = Convert.ToDouble(SW.SWGet_Name("Slap2To", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
                    Slap2Per = Convert.ToDouble(SW.SWGet_Name("Slap2Per", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
                    Slap3From = Convert.ToDouble(SW.SWGet_Name("Slap3From", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
                    Slap3To = Convert.ToDouble(SW.SWGet_Name("Slap3To", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
                    Slap3Per = Convert.ToDouble(SW.SWGet_Name("Slap3Per", "Tbl_IncomeTax", "AccountingYear", TxtAccountingYear.Text));
                }

                if (TotalIncomes <= Exemption)
                {
                    TxtTaxOnTotalIncome.Text = "0.00";
                }
                else if (TotalIncomes >= Slap1From && TotalIncomes <= Slap1To)
                {
                    TxtTaxOnTotalIncome.Text = ((TotalIncomes - Exemption) * Slap1Per / 100.00).ToString();
                }
                else if (TotalIncomes >= Slap2From && TotalIncomes <= Slap2To)
                {
                    Double Slap2Amount = TotalIncomes - Slap1To;
                    Double Slap1Amount = TotalIncomes - Exemption - Slap2Amount;
                    TxtTaxOnTotalIncome.Text = ((Slap2Amount * Slap2Per / 100.00) + (Slap1Amount * Slap1Per / 100.00)).ToString();
                }
                else
                {
                    Double Slap3Amount = TotalIncomes - Slap2To;
                    Double Slap2Amount = TotalIncomes - Slap1To - Slap3Amount;
                    Double Slap1Amount = TotalIncomes - Exemption - Slap2Amount - Slap3Amount;
                    TxtTaxOnTotalIncome.Text = ((Slap3Amount * Slap3Per / 100.00) + (Slap2Amount * Slap2Per / 100.00) + (Slap1Amount * Slap1Per / 100.00)).ToString();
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

        public void Calculation()
        {
            try
            {
                digit();
                Double Rendpaid = 0.00, Income = 0.00, Bonus = 0.00, DA = 0.00, OT = 0.00, TotalEarning = 0.00, HRA = 0.00, Conveyance = 0.00,
                    Medical = 0.00, TotalDeduction10 = 0.00, TaxOnEmployment = 0.00, TotalDeduction16 = 0.00, GrossTotalIncome = 0.00,
                    TotalDeduction80 = 0.00, TotalIncome = 0.00, TaxOnTotalIncome = 0.00, ED = 0.00, NetTaxPayable = 0.00;
                Rendpaid = Convert.ToDouble(TxtRentPaid.Text);
                Income = Convert.ToDouble(TxtIncome.Text);
                Bonus = Convert.ToDouble(TxtBonus.Text);
                DA = Convert.ToDouble(TxtDA.Text);
                OT = Convert.ToDouble(TxtOTWages.Text);
                TotalEarning = Convert.ToDouble(TxtTotalEarning.Text);
                HRA = Convert.ToDouble(TxtHRA.Text);
                Conveyance = Convert.ToDouble(TxtConveyance.Text);
                Medical = Convert.ToDouble(TxtMedical.Text);
                TotalDeduction10 = Convert.ToDouble(TxtTotalDeduction10.Text);
                TaxOnEmployment = Convert.ToDouble(TxtTaxOnEmployment.Text);
                TotalDeduction16 = Convert.ToDouble(TxtTotalDeduction16.Text);
                GrossTotalIncome = Convert.ToDouble(TxtGrossTotalIncome.Text);
                TotalDeduction80 = Convert.ToDouble(TxtTotalDeduction80.Text);
                TotalIncome = Convert.ToDouble(TxtTotalIncome.Text);
                TaxOnTotalIncome = Convert.ToDouble(TxtTaxOnTotalIncome.Text);
                ED = Convert.ToDouble(TxtED.Text);
                NetTaxPayable = Convert.ToDouble(TxtNetTaxPayable.Text);
                HRACalculation();
                HRA = Convert.ToDouble(TxtHRA.Text);

                TotalEarning = Income + Bonus + DA + OT;
                TotalDeduction10 = HRA + Conveyance + Medical;
                TotalDeduction16 = TaxOnEmployment;
                GrossTotalIncome = TotalEarning - (TotalDeduction10 + TotalDeduction16);
                TotalIncome = GrossTotalIncome - TotalDeduction80;
                TaxOnToalIncomeCalculation(TotalIncome);
                TaxOnTotalIncome = Convert.ToDouble(TxtTaxOnTotalIncome.Text);
                ED = TaxOnTotalIncome * (3 / 100.00);
                NetTaxPayable = TaxOnTotalIncome + ED;

                TxtTotalEarning.Text = TotalEarning.ToString();
                TxtTotalDeduction10.Text = TotalDeduction10.ToString();
                TxtTotalDeduction16.Text = TotalDeduction16.ToString();
                TxtTotalDeduction80.Text = TotalDeduction80.ToString();
                TxtGrossTotalIncome.Text = GrossTotalIncome.ToString();
                TxtTotalIncome.Text = TotalIncome.ToString();
                TxtED.Text = ED.ToString();
                TxtNetTaxPayable.Text = NetTaxPayable.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRentPaid_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtRentPaid.Text != "")
                {
                    Calculation();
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

        private void TxtIncome_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtIncome.Text != "")
                {
                    Calculation();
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

        private void TxtBonus_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtBonus.Text != "")
                {
                    Calculation();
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

        private void TxtDA_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtDA.Text != "")
                {
                    Calculation();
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

        private void TxtOTWages_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtOTWages.Text != "")
                {
                    Calculation();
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

        private void TxtHRA_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtHRA.Text != "")
                {
                    Calculation();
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

        private void TxtConveyance_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtConveyance.Text != "")
                {
                    Calculation();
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

        private void TxtMedical_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtMedical.Text != "")
                {
                    Calculation();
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

        private void TxtTaxOnEmployment_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtTaxOnEmployment.Text != "")
                {
                    Calculation();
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

        private void TxtTotalDeduction80_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtTotalDeduction80.Text != "")
                {
                    Calculation();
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

        private void TxtRentPaid_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtRentPaid.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblClose_Click(object sender, EventArgs e)
        {
            try
            {
                GrpHRA.Visible = false;
                GrpHRA.SendToBack();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCheck_Click(object sender, EventArgs e)
        {
            try
            {
                GrpHRA.Visible = true;
                GrpHRA.BringToFront();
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
    }
}