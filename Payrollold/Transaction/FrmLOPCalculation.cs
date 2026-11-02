using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmLOPCalculation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction;

        public FrmLOPCalculation()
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

        private void FrmLOPCalculation_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLOPCalculation);
                SW.SWRowHeaderNo(GrdLOPCalculation);
                ShowCurrentMonthYear();
                SW.SetFunctionalrights("HR", "LOP Calculation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbMonth.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ShowCurrentMonthYear()
        {
            String sMonth = DateTime.Now.ToString("MM");
            String sYear = DateTime.Now.Year.ToString();
            TxtYear.Text = sYear;
            switch (sMonth)
            {
                case "01":
                    CmbMonth.SelectedIndex = 0;
                    break;
                case "02":
                    CmbMonth.SelectedIndex = 1;
                    break;
                case "03":
                    CmbMonth.SelectedIndex = 2;
                    break;
                case "04":
                    CmbMonth.SelectedIndex = 3;
                    break;
                case "05":
                    CmbMonth.SelectedIndex = 4;
                    break;
                case "06":
                    CmbMonth.SelectedIndex = 5;
                    break;
                case "07":
                    CmbMonth.SelectedIndex = 6;
                    break;
                case "08":
                    CmbMonth.SelectedIndex = 7;
                    break;
                case "09":
                    CmbMonth.SelectedIndex = 8;
                    break;
                case "10":
                    CmbMonth.SelectedIndex = 9;
                    break;
                case "11":
                    CmbMonth.SelectedIndex = 10;
                    break;
                case "12":
                    CmbMonth.SelectedIndex = 11;
                    break;
            }
        }

        private void FrmLOPCalculation_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmLOPCalculation_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "LOP Calculation");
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

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    SW.NumbersOnly(TxtYear.Text, e);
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

        private void TxtYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtYear.Text != "")
                {
                    if (TxtYear.Text.Length == 4)
                    {

                    }
                    else
                    {
                        MessageBox.Show("Enter Valid Year", CompanyName);
                        TxtYear.Clear();
                        TxtYear.Focus();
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (SW.ValidateForm(this))
            {
                GrdLOPCalculation.Rows.Clear();
                int MonthNo = CmbMonth.SelectedIndex + 1;
                string Year = Convert.ToString(TxtYear.Text);
                System.Data.DataTable DtDataSelect = new System.Data.DataTable();
                progressBar1.Value = 0;
                progressBar1.Visible = true;
                progressBar1.Maximum = 100000;
                progressBar1.Step = 1;
                for (int j = 0; j < 100000; j++)
                {
                    progressBar1.PerformStep();
                }
                DtDataSelect = BL.SelectSalaryProcessDet(MonthNo.ToString(), Year, MdlAuto.StrAccYear, CmbCategory.Text);
                int rowcount = 0;
                for (int i = 0; i < DtDataSelect.Rows.Count; i++)
                {
                    GrdLOPCalculation.Rows.Add();
                    GrdLOPCalculation.Rows[rowcount].Cells[0].Value = DtDataSelect.Rows[i]["EmployeeCode"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[1].Value = DtDataSelect.Rows[i]["EmployeeName"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[2].Value = DtDataSelect.Rows[i]["TotalDays"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[3].Value = DtDataSelect.Rows[i]["NoOfHolidays"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[4].Value = DtDataSelect.Rows[i]["WorkedDays"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[5].Value = DtDataSelect.Rows[i]["PrevAbsent"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[6].Value = DtDataSelect.Rows[i]["Absent"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[7].Value = DtDataSelect.Rows[i]["PaidHolidayCount"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[8].Value = DtDataSelect.Rows[i]["LeaveLOP"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[9].Value = DtDataSelect.Rows[i]["LateCount"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[10].Value = DtDataSelect.Rows[i]["LateCountLOP"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[11].Value = DtDataSelect.Rows[i]["Below8HrsMins"].ToString();
                    GrdLOPCalculation.Rows[rowcount].Cells[12].Value = DtDataSelect.Rows[i]["Below8HrsLOP"].ToString();
                    rowcount++;
                }
                progressBar1.Visible = false;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "LOP Calculation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdLOPCalculation.Rows.Clear();
                    StrAction = "Save";
                    CmbMonth.Enabled = true;
                    CmbCategory.Enabled = true;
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

        private void GrdLOPCalculation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLOPCalculation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLOPCalculation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLOPCalculation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(GrdLOPCalculation.Rows[0].Cells[0].Value) != "")
            {
                Excel.Application xlApp;
                Excel.Workbook xlWorkBook;
                Excel.Worksheet xlWorkSheet;

                object misValue = System.Reflection.Missing.Value;

                xlApp = new Excel.Application();
                xlWorkBook = xlApp.Workbooks.Add(misValue);
                xlWorkSheet = (Excel.Worksheet)xlWorkBook.Worksheets.get_Item(1);

                xlApp.Columns.ColumnWidth = 15;

                System.Data.DataTable dt = new System.Data.DataTable();
                System.Data.DataTable DtData = new System.Data.DataTable();
                System.Data.DataTable DtAllocate = new System.Data.DataTable();
                dt = DtData;

                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("EmployeeName", typeof(String)));
                DtData.Columns.Add(new DataColumn("TotalDays", typeof(Double)));
                DtData.Columns.Add(new DataColumn("NoOfHolidays", typeof(Double)));
                DtData.Columns.Add(new DataColumn("WorkedDays", typeof(Double)));
                DtData.Columns.Add(new DataColumn("AbsentDaysWithCntsLeave", typeof(Double)));
                DtData.Columns.Add(new DataColumn("PaidHolidayCount", typeof(Double)));
                DtData.Columns.Add(new DataColumn("LeaveLOP", typeof(Double)));
                DtData.Columns.Add(new DataColumn("LateCount", typeof(Double)));
                DtData.Columns.Add(new DataColumn("LateCountLOP", typeof(Double)));
                DtData.Columns.Add(new DataColumn("Below8HrsMins", typeof(Double)));
                DtData.Columns.Add(new DataColumn("Below8HrsLOP", typeof(Double)));

                for (int i = 0; i < GrdLOPCalculation.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["EmployeeCode"] = "'" + Convert.ToString(GrdLOPCalculation.Rows[i].Cells[0].Value);
                    DRow["EmployeeName"] = Convert.ToString(GrdLOPCalculation.Rows[i].Cells[1].Value);
                    DRow["TotalDays"] = Convert.ToDouble(GrdLOPCalculation.Rows[i].Cells[2].Value);
                    DRow["NoOfHolidays"] = Convert.ToDouble(GrdLOPCalculation.Rows[i].Cells[3].Value);
                    DRow["WorkedDays"] = Convert.ToDouble(GrdLOPCalculation.Rows[i].Cells[4].Value);
                    DRow["AbsentDaysWithCntsLeave"] = Convert.ToDouble(GrdLOPCalculation.Rows[i].Cells[5].Value);
                    DRow["PaidHolidayCount"] = Convert.ToDouble(GrdLOPCalculation.Rows[i].Cells[6].Value);
                    DRow["LeaveLOP"] = Convert.ToDouble(GrdLOPCalculation.Rows[i].Cells[7].Value);
                    DRow["LateCount"] = Convert.ToDouble(GrdLOPCalculation.Rows[i].Cells[8].Value);
                    DRow["LateCountLOP"] = Convert.ToDouble(GrdLOPCalculation.Rows[i].Cells[9].Value);
                    DRow["Below8HrsMins"] = Convert.ToDouble(GrdLOPCalculation.Rows[i].Cells[10].Value);
                    DRow["Below8HrsLOP"] = Convert.ToDouble(GrdLOPCalculation.Rows[i].Cells[11].Value);
                    DtData.Rows.Add(DRow);
                }
                xlWorkSheet.get_Range("A2", "T2").Font.Bold = true;
                xlWorkSheet.get_Range("A2", "T2").Font.Size = 11;
                xlWorkSheet.get_Range("A2", "T2").HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                xlWorkSheet.get_Range("A2", "T2").Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.YellowGreen);
                xlWorkSheet.get_Range("A3", "AE1048576").Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Brown);
                string[] sHeader = new string[] { "Month:", CmbMonth.Text, "Year:", TxtYear.Text };
                xlApp.Cells[1, 1] = sHeader[0];
                xlApp.Cells[1, 2] = sHeader[1];
                xlApp.Cells[1, 3] = sHeader[2];
                xlApp.Cells[1, 4] = sHeader[3];
                xlApp.Columns.AutoFit();
                int Count = 0;
                for (int k = 2; k - 1 < dt.Columns.Count + 1; k++)
                {
                    xlApp.Cells[2, k - 1] = dt.Columns[k - 2].ColumnName;
                    Count++;
                }

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    for (int j = 0; j < dt.Columns.Count; j++)
                    {
                        xlApp.Cells[i + 3, j + 1] = dt.Rows[i][dt.Columns[j].ColumnName].ToString();
                    }
                }

                xlApp.Columns.AutoFit();
                //xlWorkBook.SaveAs("Download1.xls", Excel.XlFileFormat.xlWorkbookNormal, misValue, misValue, misValue, misValue, Excel.XlSaveAsAccessMode.xlExclusive, misValue, misValue, misValue, misValue, misValue);
                xlWorkBook.Close(true, misValue, misValue);
                xlApp.Quit();
            }
        }

        private void GrdLOPCalculation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdLOPCalculation, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdLOPCalculation);
                }
                SW.SWRowHeaderNo(GrdLOPCalculation);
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
