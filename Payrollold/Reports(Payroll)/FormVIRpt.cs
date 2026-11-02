using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.IO;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using System.Data.SqlClient;
using System.Collections;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FormVIRpt : Form
    {
        public FormVIRpt()
        {
            InitializeComponent();
        }
        String AccYear = MdlAuto.StrAccYear;
        SWOTCommon SW = new SWOTCommon();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        private int WM_QUERYENDSESSION = 0x11;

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
            else if (m.Msg.Equals(WM_QUERYENDSESSION))
            {
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
            base.WndProc(ref m);
        }
        private void FormVIRpt_Load(object sender, EventArgs e)
        {
            TxtAccYear.Text = DateTime.Now.Year.ToString();
        }

        private void FormVIRpt_FormClosing(object sender, FormClosingEventArgs e)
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
                }
                e.Cancel = true;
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

        private void button1_Click(object sender, EventArgs e)
        {
            PrintDocument pd = c1FlexGrid1.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            c1FlexGrid1.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWTxtBoxReadOnlyFalse(this);
                SW.SWTxtLockedFalse(this);

                Microsoft.Office.Interop.Excel.Application Xls = new Microsoft.Office.Interop.Excel.Application();
                Microsoft.Office.Interop.Excel.Workbook XlWkBk = default(Microsoft.Office.Interop.Excel.Workbook);

                String a = Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\Form VI ( Under NFH Act )New.xlsx";
                SaveFileDialog SV1 = new SaveFileDialog();


                XlWkBk = Xls.Workbooks.Add(a);
                Xls.Visible = true;
                System.Data.DataTable AllocateTbl = new System.Data.DataTable();
                System.Data.DataTable DtData = new System.Data.DataTable();
                // Xls.Workbooks.Open(a,"","","","","","","","","","","","","","");
                DataRow DRow = null;

                DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("EmployeeName", typeof(String)));
                DtData.Columns.Add(new DataColumn("FatherName", typeof(String)));
                for (int Cols = 4; Cols < c1FlexGrid1.Cols.Count; Cols++)
                {
                    //DtData.Columns.Add(new DataColumn(c1FlexGrid1[0,Cols].ToString(), typeof(String)));
                    DtData.Columns.Add(new DataColumn(("ColumnName"+ "+" +Cols).ToString(), typeof(String)));

                }
                for (int i = 2; i < c1FlexGrid1.Rows.Count; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["EmployeeCode"] = "'" + Convert.ToString(c1FlexGrid1[i, 1]);
                    DRow["EmployeeName"] = Convert.ToString(c1FlexGrid1[i, 2]);
                    DRow["FatherName"] = Convert.ToString(c1FlexGrid1[i, 3]);
                    for (int Cols = 4; Cols < c1FlexGrid1.Cols.Count; Cols++)
                    {
                        //DRow[c1FlexGrid1[0, Cols].ToString()] = Convert.ToString(c1FlexGrid1[i, Cols]);
                        DRow[("ColumnName" + "+" + Cols).ToString()] = Convert.ToString(c1FlexGrid1[i, Cols]);

                    }
                    DtData.Rows.Add(DRow);
                }

                int Count = 0;
                for (int k = 0; k <= 2; k++)
                {
                    Xls.Cells[10, k + 1] = DtData.Columns[k].ColumnName;
                    // Xls.get_Range(10, k + 1).Font.Bold = true;
                    Count++;
                }
                DataTable DtHolidays = new DataTable();
                DtHolidays = BL.SelectFormD("", "Holidays", "", TxtAccYear.Text);
                for (int k = 0; k < DtHolidays.Rows.Count; k++)
                {
                    Xls.Cells[10, k + 4] = DtHolidays.Rows[k]["Description"].ToString();

                    //Xls.Cells[10, k + 1] = DtData.Columns[k].ColumnName;
                   // Xls.get_Range(10, k + 1).Font.Bold = true;
                    Count++;
                }

                for (int K = 0; K < DtData.Rows.Count; K++)
                {
                    for (int j = 0; j < DtData.Columns.Count; j++)
                    {
                        Xls.Cells[K + 11, j + 1] = DtData.Rows[K][DtData.Columns[j].ColumnName].ToString();
                        Xls.Cells[K + 11, j + 1].Borders();

                    }
                }
                // Xls.Cells[c1FlexGrid1.Rows.Count, DtData.Columns.Count];
                Xls.get_Range("A10", "V10").Font.Bold = true;

                //Xls.Cells[7, 8] = MenEmployee.Text;
                //Xls.Cells[9, 8] = WomenEmp.Text;
                //Xls.Cells[11, 4] = TotalEmp.Text;

                //xlApp.Cells[].WrapText = true;
                object Xlpath;
                Xlpath = Xls.GetSaveAsFilename("Download Template", "Excel (*.xls), *.xls", 1, "Save As", "Button Text");
                if (Xlpath is string)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Fixed = 2;
            c1FlexGrid1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            c1FlexGrid1.Rows[0].AllowMerging = true;
            c1FlexGrid1.Rows[1].AllowMerging = true;
            //if (c1FlexGrid1.Cols.Count > 0)
            //{
            //    c1FlexGrid1.Cols.Remove();
            //}

            DataTable DtHolidays = new DataTable();
            DtHolidays = BL.SelectFormD("", "Holidays", "", TxtAccYear.Text);
            if (DtHolidays.Rows.Count > 0)
            {
                c1FlexGrid1.Cols.Count = 3;
                c1FlexGrid1[0, 1] = "Employee Name";
                c1FlexGrid1[0, 2] = "Father Name";
                for (int i = 0; i < DtHolidays.Rows.Count; i++)
                {
                    c1FlexGrid1.Cols.Add();
                    c1FlexGrid1[0, i + 3] = DtHolidays.Rows[i]["Description"].ToString();
                    //c1FlexGrid1.Cols.Add();
                    c1FlexGrid1[1, i + 3] = Convert.ToDateTime(DtHolidays.Rows[i]["LeaveDate"]).ToString("dd/MM/yyyy");
                }
                DataTable DtEmp = new DataTable();
                DtEmp = BL.SelectFormD("", "Employees", "", "");
                if (DtEmp.Rows.Count > 0)
                {
                    for (int P = 0; P < DtEmp.Rows.Count; P++)
                    {
                        c1FlexGrid1.Rows.Add();
                        c1FlexGrid1[P + 2, 0] = DtEmp.Rows[P]["EmployeeCode"].ToString();
                        c1FlexGrid1[P + 2, 1] = DtEmp.Rows[P]["EmployeeName"].ToString();
                        c1FlexGrid1[P + 2, 2] = DtEmp.Rows[P]["SpouseName"].ToString();
                    }
                    DataTable DtEmpInFo = new DataTable();
                    for (int Cols = 4; Cols <= c1FlexGrid1.Cols.Count-1; Cols++)
                    {
                        for (int Emp = 2; Emp <= c1FlexGrid1.Rows.Count - 2; Emp++)
                        {
                            DtEmpInFo = BL.SelectFormD(c1FlexGrid1[Emp, 0].ToString(), "EmpInFo", c1FlexGrid1[1, Cols].ToString(), "");

                            for (int j = 0; j < DtEmpInFo.Rows.Count; j++)
                            {
                                if (DtEmpInFo.Rows.Count > 0)
                                {
                                    c1FlexGrid1[Emp, Cols] = DtEmpInFo.Rows[j]["AttendanceStatus"].ToString();
                                }
                            }
                        }
                    }
                }
            }
           // c1FlexGrid1.Cols.Remove(c1FlexGrid1.Cols.Count - ((DtHolidays.Rows.Count + 3)));
            c1FlexGrid1.AutoSizeCols();
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 2;
        }
    }
}
