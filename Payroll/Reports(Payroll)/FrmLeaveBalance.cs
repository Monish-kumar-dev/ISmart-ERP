using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;

using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;


namespace SWOT_MFG
{
    public partial class FrmLeaveBalance : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();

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
        public FrmLeaveBalance()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text == "Summary")
                {
                    DataTable DT = new DataTable();
                    DT = BL.SelectLeaveBalance(SW.SWDateNow().ToString("dd/MM/yyyy"), "LeaveCalNow", MdlAuto.StrAccYearNew, "");
                    GridTrade.DataSource = DT;
                    SW.SWRowHeaderNocomp(GridTrade);
                    GridTrade.AutoSizeCols();
                }
                else
                {
                    GridTrade.DataSource = null;
                    DataTable DT = new DataTable();
                    DT = BL.SelectLeaveBalance(SW.SWDateNow().ToString("dd/MM/yyyy"), "LeaveCalNow", MdlAuto.StrAccYearNew, "");
                    DataTable DT1 = new DataTable();
                    DT1 = BL.SelectLeaveBalance(SW.SWDateNow().ToString("dd/MM/yyyy"), "LeaveDeduction", MdlAuto.StrAccYearNew, "");
                    GridTrade.Rows = 1;
                    GridTrade.Cols = 11;
                    GridTrade[0, 1] = "Employee Code";
                    GridTrade[0, 2] = "Employee Name";
                    GridTrade[0, 3] = "Leave Type";
                    GridTrade[0, 4] = "Leave Opening";
                    GridTrade[0, 5] = "Current Month";
                    GridTrade[0, 6] = "Leave Deduction";
                    GridTrade[0, 7] = "Balance Leave";
                    GridTrade[0, 8] = "Deduction Date";
                    GridTrade[0, 9] = "Leave Type";
                    GridTrade[0, 10] = "Deduction Days";

                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridTrade.Rows = GridTrade.Rows + 1;
                        GridTrade.set_IsSubtotal(GridTrade.Rows - 1, true);
                        GridTrade.set_RowOutlineLevel(GridTrade.Rows - 1, 0);
                        //GridTrade[GridTrade.Rows - 1, 1] = DT.Rows[i]["EmployeeCode"];
                        GridTrade[GridTrade.Rows - 1, 1] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", DT.Rows[i]["EmployeeCode"].ToString());
                        GridTrade[GridTrade.Rows - 1, 2] = DT.Rows[i]["EmployeeName"];
                        GridTrade[GridTrade.Rows - 1, 3] = DT.Rows[i]["LeaveType"];
                        GridTrade[GridTrade.Rows - 1, 4] = DT.Rows[i]["LeaveOpening"];
                        GridTrade[GridTrade.Rows - 1, 5] = DT.Rows[i]["CurrentMonth"];
                        GridTrade[GridTrade.Rows - 1, 6] = DT.Rows[i]["LeaveDeduction"];
                        GridTrade[GridTrade.Rows - 1, 7] = DT.Rows[i]["BalanceLeave"];

                        if (DT1.Rows.Count > 0)
                        {
                            for (int j = 0; j < DT1.Rows.Count; j++)
                            {
                                if (DT.Rows[i]["EmployeeCode"].ToString() == DT1.Rows[j]["EmployeeCode"].ToString() && DT.Rows[i]["LeaveType"].ToString() == DT1.Rows[j]["AttendanceStatus"].ToString())
                                {
                                    GridTrade.Rows = GridTrade.Rows + 1;
                                    GridTrade.set_IsSubtotal(GridTrade.Rows - 1, false);
                                    GridTrade[GridTrade.Rows - 1, 8] = DT1.Rows[j]["AttendanceDate"];
                                    GridTrade[GridTrade.Rows - 1, 9] = DT1.Rows[j]["AttendanceStatus"].ToString();
                                    GridTrade[GridTrade.Rows - 1, 10] = DT1.Rows[j]["LeaveDays"];
                                }
                            }
                        }
                    }
                    SW.SWRowHeaderNocomp(GridTrade);
                    GridTrade.AutoSizeCols();
                }
            }
            catch (Exception ex)
            {
                BtnProcess.Enabled = true;
                MessageBox.Show(""+ex);
            }
        }

      

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GridTrade.DataSource = null;
            GridTrade.Rows = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GridTrade.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GridTrade.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GridTrade.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
           
        }

        private void TradeReport_Load(object sender, EventArgs e)
        {

        }

        private void TurnOverReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

    }
}
