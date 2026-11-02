using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class Upload : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String ErrorResult;

        public Upload()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnDownload_Click(object sender, EventArgs e)
        {
            try
            {
                Microsoft.Office.Interop.Excel.Application Xls = new Microsoft.Office.Interop.Excel.Application();
                Microsoft.Office.Interop.Excel.Workbook XlWkBk = default(Microsoft.Office.Interop.Excel.Workbook);

                String a = Path.GetDirectoryName(Application.ExecutablePath) + "\\AttendanceTemplate.xlsx";
                SaveFileDialog SV1 = new SaveFileDialog();

                XlWkBk = Xls.Workbooks.Add(a);
                Xls.Visible = true;

                object Xlpath;
                Xlpath = Xls.GetSaveAsFilename("Download Template", "Excel (*.xls), *.xls", 1, "Save As", "Button Text");
                if (Xlpath is String)
                {
                    XlWkBk.SaveAs(Xlpath,
                          Microsoft.Office.Interop.Excel.XlFileFormat.xlWorkbookNormal,
                          Type.Missing,
                          Type.Missing,
                          false,
                          false,
                          Microsoft.Office.Interop.Excel.XlSaveAsAccessMode.xlExclusive,
                          false,
                          false,
                          Type.Missing,
                          Type.Missing,
                          Type.Missing);
                }
                XlWkBk.Close(true, Type.Missing, Type.Missing);
                Xls.Quit();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWTxtBoxReadOnlyFalse(this);
                SW.SWTxtLockedFalse(this);
                OpenFileDialog openFileDialog1 = new OpenFileDialog();
                openFileDialog1.Title = "Select a File";
                openFileDialog1.FileName = "";
                openFileDialog1.Filter = "Excel files|*.xls;*.xlsx";
                String ChosenFile = "";
                if (openFileDialog1.ShowDialog() == DialogResult.OK)
                {
                    ChosenFile = openFileDialog1.FileName;
                }
                if (ChosenFile == String.Empty)
                {
                    return;
                }
                TxtFileName.Text = ChosenFile.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtFileName.Text != "")
                {
                    if (MessageBox.Show("Do You Want To Upload The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                         string msg = ExcelToDataTable();
                        if (ErrorResult == "No Error")
                        {
                            MessageBox.Show(msg, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            TxtFileName.Clear();
                            TxtFileName.Focus();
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
                if (TxtFileName.Text != "")
                {
                    System.Diagnostics.Process.Start(TxtFileName.Text);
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

        private void FrmUpload_FormClosing(object sender, FormClosingEventArgs e)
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

        private void TxtFileName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtFileName_KeyPress(object sender, KeyPressEventArgs e)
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

        public String ExcelToDataTable()
        {
            Blayer BL = new Blayer();
            System.Data.DataSet DtAllocate = new System.Data.DataSet();
            System.IO.FileInfo VarFile = new System.IO.FileInfo(TxtFileName.Text);
            string StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\";
            string StrFileName = "Attendance" + DateTime.Now.ToString("ddMMyyyyhhmmss") + ".xls";
            VarFile.CopyTo(StrFolderPath + StrFileName);
            DtAllocate = BL.GetExcel(TxtFileName.Text, "[Sheet1$]");
            DataSet DsReturn = new DataSet();
            System.Data.DataTable dTable = new System.Data.DataTable();
            dTable = DtAllocate.Tables[0];
            System.Data.DataTable AllocateTbl = new System.Data.DataTable();
            System.Data.DataTable dtSaveA = new System.Data.DataTable();
            DataRow dr = null;

            dtSaveA.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("AttendanceDate", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("AttendanceTime", typeof(string)));
            dtSaveA.Columns.Add(new DataColumn("InOutFlag", typeof(string)));
            for (int i = 0; i < dTable.Rows.Count; i++)
            {
                dr = dtSaveA.NewRow();
                dr["EmployeeCode"] = dTable.Rows[i]["Employee Code"].ToString();
                dr["AttendanceDate"] = dTable.Rows[i]["Attendance Date"].ToString();
                dr["AttendanceTime"] = Convert.ToDateTime(dTable.Rows[i]["Attendance Time"].ToString()).ToString("HH:mm");
                dr["InOutFlag"] = dTable.Rows[i]["In/Out Flag"].ToString();
                dtSaveA.Rows.Add(dr);
                AllocateTbl = dtSaveA;
            }
            DsReturn = BL.Upload(AllocateTbl);
            ErrorResult = BL.checkErrorinDatatable(AllocateTbl);
            if (ErrorResult == "No Error")
            {

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
            return DsReturn.Tables[0].Rows[0][0].ToString();
        }

        private void Upload_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                TxtFileName.Clear();
                this.Hide();
                e.Cancel = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Upload_KeyPress(object sender, KeyPressEventArgs e)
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
    }
}
