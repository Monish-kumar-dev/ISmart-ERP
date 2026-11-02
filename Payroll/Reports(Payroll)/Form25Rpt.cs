using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.IO;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using System.Data.SqlClient;


namespace SWOT_MFG
{
    public partial class Form25Rpt : Form
    {
        String AccYear = MdlAuto.StrAccYear;
        SWOTCommon SW = new SWOTCommon();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public Form25Rpt()
        {
            InitializeComponent();
        }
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
        private void Form25Rpt_Load(object sender, EventArgs e)
        {
            CmbPrint.SelectedIndex = 0;
        }

        private void Form25Rpt_FormClosing(object sender, FormClosingEventArgs e)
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Employee":
                    SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster where WorkingStatus='Active' ", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Employee":
                    TxtEmployeeCode.Text = FrmView.listvar;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                    //DataTable DtEmp = new DataTable();
                    //DtEmp = BL.SelectForm25(TxtEmployeeCode.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "EmployeeDetails");
                    //if (DtEmp.Rows.Count > 0)
                    //{
                    //    for (int i = 0; i < DtEmp.Rows.Count; i++)
                    //    {
                    //        c1FlexGrid1[i + 2, 1] = DtEmp.Rows[0]["EmployeeCode"].ToString();
                    //        c1FlexGrid1[i + 2, 2] = DtEmp.Rows[0]["EmployeeName"].ToString();
                    //        c1FlexGrid1[i + 2, 3] = "";
                    //        c1FlexGrid1[i + 2, 4] = DtEmp.Rows[0]["SpouseName"].ToString();
                    //        c1FlexGrid1[i + 2, 5] = DtEmp.Rows[0]["DesignationName"].ToString();
                    //        c1FlexGrid1[i + 2, 6] = "";
                    //        c1FlexGrid1[i + 2, 7] = "Chennai";
                    //        c1FlexGrid1[i + 2, 8] = DtEmp.Rows[0]["DateOfBirth"].ToString();
                    //        c1FlexGrid1[i + 2, 9] = DtEmp.Rows[0]["month"].ToString() + "-" + TxtYear.Text.Substring(2, 2);
                    //    }
                    //}
                    break;
            }
        }

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Employee");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Form25");
            FrmV.ShowDialog(this);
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
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Form25");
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Form25");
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

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtYear.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("yyyy");
          
        }

        private void TxtEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 2;
            SW.SWCntrlsClear(this);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Cols.Frozen = 2;
            c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            c1FlexGrid1.Rows.Fixed = 2;

            c1FlexGrid1.Rows[0].AllowMerging = true;
            c1FlexGrid1.Rows[1].AllowMerging = true;
            c1FlexGrid1.Cols[1].AllowMerging = true;
            c1FlexGrid1.Cols[2].AllowMerging = true;
            c1FlexGrid1.Cols[3].AllowMerging = true;
            c1FlexGrid1.Cols[4].AllowMerging = true;
            c1FlexGrid1.Cols[5].AllowMerging = true;
            c1FlexGrid1.Cols[6].AllowMerging = true;
            c1FlexGrid1.Cols[7].AllowMerging = true;
            c1FlexGrid1.Cols[8].AllowMerging = true;
            c1FlexGrid1.Cols[9].AllowMerging = true;

            // c1FlexGrid1.Cols[2].AllowMerging = true;

            c1FlexGrid1.Cols.Count = 10;
            c1FlexGrid1[0, 1] = "Employee Code";
            c1FlexGrid1[0, 2] = "Employee Name";
            c1FlexGrid1[1, 1] = "Employee Code";
            c1FlexGrid1[1, 2] = "Employee Name";
            c1FlexGrid1[0, 3] = "No In The Regidter Of Work";
            c1FlexGrid1[1, 3] = "No In The Regidter Of Work";
            c1FlexGrid1[0, 4] = "Father Name";
            c1FlexGrid1[1, 4] = "Father Name";
            c1FlexGrid1[0, 5] = "Designation";
            c1FlexGrid1[1, 5] = "Designation";
            c1FlexGrid1[0, 6] = "Group Of Relay No";
            c1FlexGrid1[1, 6] = "Group Of Relay No";
            c1FlexGrid1[0, 7] = "Place Of Employment";
            c1FlexGrid1[1, 7] = "Place Of Employment";
            c1FlexGrid1[0, 8] = "DOB";
            c1FlexGrid1[1, 8] = "DOB";
            c1FlexGrid1[0, 9] = "Period Of Work";
            c1FlexGrid1[1, 9] = "Period Of Work";

            int monthDays = DateTime.DaysInMonth(Convert.ToInt32(TxtYear.Text), CmbMonth.SelectedIndex + 1);
            c1FlexGrid1.Cols.Add(monthDays);
            ///Dates///
            ///
            for (int i = 1; i <= monthDays; i++)
            {
                c1FlexGrid1[0, i + 9] = "Dates";
                c1FlexGrid1[1, i + 9] = i;
                c1FlexGrid1.AutoSizeCols();
                c1FlexGrid1.Cols[i + 9].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            }

            int a = c1FlexGrid1.Cols.Count;
            c1FlexGrid1.Cols.Count = a + 13;
            c1FlexGrid1[0, a] = "Number and date of exempting year";
            c1FlexGrid1[1, a] = "Number and date of exempting year";
            c1FlexGrid1[0, a + 1] = "year";
            c1FlexGrid1[1, a + 1] = "year";
            c1FlexGrid1.Cols[a].AllowMerging = true;
            c1FlexGrid1.Cols[a + 1].AllowMerging = true;

            c1FlexGrid1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Rows[1].TextAlign = TextAlignEnum.CenterCenter;

            c1FlexGrid1[0, a + 2] = "Weekly rest days lost due to the exempting order in";
            c1FlexGrid1[0, a + 3] = "Weekly rest days lost due to the exempting order in";
            c1FlexGrid1[0, a + 4] = "Weekly rest days lost due to the exempting order in";
            c1FlexGrid1[0, a + 5] = "Weekly rest days lost due to the exempting order in";

            c1FlexGrid1[1, a + 2] = "January to March";
            c1FlexGrid1[1, a + 3] = "April to June";
            c1FlexGrid1[1, a + 4] = "July to September";
            c1FlexGrid1[1, a + 5] = "October to March";

            c1FlexGrid1[0, a + 6] = "Date of compensatory holiday given in";
            c1FlexGrid1[0, a + 7] = "Date of compensatory holiday given in";
            c1FlexGrid1[0, a + 8] = "Date of compensatory holiday given in";
            c1FlexGrid1[0, a + 9] = "Date of compensatory holiday given in";

            c1FlexGrid1[1, a + 6] = "January to March";
            c1FlexGrid1[1, a + 7] = "April to June";
            c1FlexGrid1[1, a + 8] = "July to September";
            c1FlexGrid1[1, a + 9] = "October to March";

            c1FlexGrid1[0, a + 10] = "Lost rest days carried on the next year";
            c1FlexGrid1[1, a + 10] = "Lost rest days carried on the next year";
            c1FlexGrid1[0, a + 11] = "Details of Accident Insurance scheme,if any";
            c1FlexGrid1[1, a + 11] = "Details of Accident Insurance scheme,if any";
            c1FlexGrid1[0, a + 12] = "Remarks";
            c1FlexGrid1[1, a + 12] = "Remarks";
            c1FlexGrid1.Cols[a + 10].AllowMerging = true;
            c1FlexGrid1.Cols[a + 11].AllowMerging = true;
            c1FlexGrid1.Cols[a + 12].AllowMerging = true;

            c1FlexGrid1.Rows.Count = 2;
            DataTable DtEmp = new DataTable();
            DtEmp = BL.SelectForm25(TxtEmployeeCode.Text, Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "AllEmployeeDetails", 0, "","","","","","","");
            if (DtEmp.Rows.Count > 0)
            {
                for (int i = 0; i < DtEmp.Rows.Count; i++)
                {
                    c1FlexGrid1.Rows.Add();
                  //  c1FlexGrid1[i + 2, 1] = DtEmp.Rows[i]["EmployeeCode"].ToString();
                    c1FlexGrid1[i + 2, 1] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", DtEmp.Rows[i]["EmployeeCode"].ToString());
                    c1FlexGrid1[i + 2, 2] = DtEmp.Rows[i]["EmployeeName"].ToString();
                    c1FlexGrid1[i + 2, 3] = "";
                    c1FlexGrid1[i + 2, 4] = DtEmp.Rows[i]["SpouseName"].ToString();
                    c1FlexGrid1[i + 2, 5] = DtEmp.Rows[i]["DesignationName"].ToString();
                    c1FlexGrid1[i + 2, 6] = "";
                    c1FlexGrid1[i + 2, 7] = "Chennai";
                    c1FlexGrid1[i + 2, 8] =Convert.ToDateTime(DtEmp.Rows[i]["DateOfBirth"]).ToString("dd/MM/yyyy");
                    c1FlexGrid1[i + 2, 9] = DtEmp.Rows[i]["month"].ToString() + "-" + TxtYear.Text.Substring(2, 2);
                }
            }
            DataTable dtDate = new DataTable();
            //int l = 0;
            for (int j = 2; j < c1FlexGrid1.Rows.Count; j++)
            {
                dtDate = BL.SelectForm25(c1FlexGrid1[j, 1].ToString(), Convert.ToString(CmbMonth.SelectedIndex + 1), TxtYear.Text, "Dates",0,"","","","","","","");
                if (dtDate.Rows.Count > 0)
                {
                    string da = Convert.ToDateTime(dtDate.Rows[0]["attendancedate"]).ToString("dd");
                    int da1 = Convert.ToInt32(da);
                    if (da1 == 1)
                    {
                        for (int k = 0; k < dtDate.Rows.Count; k++)
                        {
                            if (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "Present")
                            {
                                c1FlexGrid1[j, k + 10] = "X";
                            }
                            else if (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "Absent")
                            {
                                c1FlexGrid1[j, k + 10] = "A";
                            }
                            else
                            {
                                c1FlexGrid1[j, k + 10] = dtDate.Rows[k]["AttendanceStatus"].ToString();
                            }
                        }
                    }
                    else
                    {
                        for (int k = 0; k < dtDate.Rows.Count; k++)
                        {
                            if (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "Present")
                            {
                                c1FlexGrid1[j, k + 10 + da1 - 1] = "X";
                            }
                            else if (Convert.ToString(dtDate.Rows[k]["AttendanceStatus"]) == "Absent")
                            {
                                c1FlexGrid1[j, k + 10 + da1 - 1] = "A";
                            }
                            else
                            {
                                c1FlexGrid1[j, k + 10 + da1 - 1] = dtDate.Rows[k]["AttendanceStatus"].ToString();
                            }
                        }
                    }
                }
                //l++;
                c1FlexGrid1.AutoSizeCols();
                SWRowHeaderNoComp(c1FlexGrid1);


            }
        }
        public void SWRowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 2; y++)
                {
                    GV[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWTxtBoxReadOnlyFalse(this);
                SW.SWTxtLockedFalse(this);
                
                Microsoft.Office.Interop.Excel.Application Xls = new Microsoft.Office.Interop.Excel.Application();
                Microsoft.Office.Interop.Excel.Workbook XlWkBk = default(Microsoft.Office.Interop.Excel.Workbook);

                String a = Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\Form 25.xlsx";
                SaveFileDialog SV1 = new SaveFileDialog();

                XlWkBk = Xls.Workbooks.Add(a);
                Xls.Visible = true;
                System.Data.DataTable AllocateTbl = new System.Data.DataTable();
                System.Data.DataTable DtData = new System.Data.DataTable();
                // Xls.Workbooks.Open(a,"","","","","","","","","","","","","","");
                DataRow DRow = null;

                DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("Name of the worker", typeof(String)));
                DtData.Columns.Add(new DataColumn("Number in the register of workes", typeof(String)));
                DtData.Columns.Add(new DataColumn("Fathers Name", typeof(String)));
                DtData.Columns.Add(new DataColumn("Designation or nature of work", typeof(String)));
                DtData.Columns.Add(new DataColumn("Group or relay number", typeof(String)));
                DtData.Columns.Add(new DataColumn("Place of employment", typeof(String)));
                DtData.Columns.Add(new DataColumn("Date of birth", typeof(String)));
                DtData.Columns.Add(new DataColumn("Period of work", typeof(String)));
               // DtData.Columns.Add(new DataColumn("Cash value of concessional supply of essential commodities", typeof(String)));
                int monthDays = DateTime.DaysInMonth(Convert.ToInt32(TxtYear.Text), CmbMonth.SelectedIndex + 1);
                for (int D = 0; D <=monthDays; D++)
                {
                    DtData.Columns.Add(new DataColumn(D.ToString(), typeof(String)));
                }

                for (int i = 0; i < c1FlexGrid1.Rows.Count; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["EmployeeCode"] = "'" + Convert.ToString(c1FlexGrid1[i, 1]);
                    DRow["Name of the worker"] = Convert.ToString(c1FlexGrid1[i, 2]);
                    DRow["Number in the register of workes"] = Convert.ToString(c1FlexGrid1[i, 3]);
                    DRow["Fathers Name"] = Convert.ToString(c1FlexGrid1[i, 4]);
                    DRow["Designation or nature of work"] = Convert.ToString(c1FlexGrid1[i, 5]);
                    DRow["Group or relay number"] = Convert.ToString(c1FlexGrid1[i, 6]);
                    DRow["Place of employment"] = Convert.ToString(c1FlexGrid1[i, 7]);
                    DRow["Date of birth"] = Convert.ToString(c1FlexGrid1[i, 8]);
                    DRow["Period of work"] = Convert.ToString(c1FlexGrid1[i, 9]);
                    for (int D = 0; D <= monthDays; D++)
                    {
                        DRow[D.ToString()] = Convert.ToString(c1FlexGrid1[i, D + 9]);
                    }
                    //DRow["Cash value of concessional supply of essential commodities"] = Convert.ToString(c1FlexGrid1[i, 10]);
                    DtData.Rows.Add(DRow);
                }

                for (int K = 0; K < DtData.Rows.Count; K++)
                {
                    for (int j = 0; j < DtData.Columns.Count; j++)
                    {
                        Xls.Cells[K + 7, j + 1] = DtData.Rows[K][DtData.Columns[j].ColumnName].ToString();
                    }
                }

                //Xls.Cells[c1FlexGrid1.Rows.Count, DtData.Columns.Count].Font.Bold = true;
                //Xls.Cells[5, "AX"] =CmbMonth.Text +" "+TxtYear.Text;
                //Xls.Columns.AutoFit();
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
    }
}
