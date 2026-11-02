using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmWagesRegister : Form
    {
        String AccYear = MdlAuto.StrAccYear;
        SWOTCommon SW = new SWOTCommon();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        Blayer BL = new Blayer();
        DataTable DtSal = new DataTable();

        public FrmWagesRegister()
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Cols.Frozen = 2;
            c1FlexGrid1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            if (CmbMonth.Text != "" && TxtYear.Text != "")
            {
                int Month = CmbMonth.SelectedIndex + 1;
                DtSal.Rows.Clear();
                DtSal = BL.SelectFormD("", "SelectAll", Month.ToString(), TxtYear.Text);
                if (DtSal.Rows.Count > 0)
                {
                    c1FlexGrid1.DataSource = DtSal;
                    //for (int i = 0; i < DtSal.Rows.Count; i++)
                    //{
                    //    c1FlexGrid1.Rows.Add();
                    //    c1FlexGrid1[i + 1, 1] = DtSal.Rows[i]["EmployeeCode"].ToString();
                    //    c1FlexGrid1[i + 1, 2] = DtSal.Rows[i]["EmployeeName"].ToString();
                    //    c1FlexGrid1[i + 1, 3] = DtSal.Rows[i]["DesignationName"].ToString();
                    //    //c1FlexGrid1.DataSource = DtSal.Rows[i][""].ToString();
                    //}
                }
                c1FlexGrid1.AutoSizeCols();
                SW.SWRowHeaderNocomp(c1FlexGrid1);

                for (int c = 4; c < c1FlexGrid1.Cols.Count; c++)
                {
                    c1FlexGrid1.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    c1FlexGrid1.SubtotalPosition = SubtotalPositionEnum.BelowData;
                }
            }
            else
            {
                MessageBox.Show("Select Month & Year",SW.strCompanyName);
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            DtSal.Rows.Clear();
            SW.SWCntrlsClear(this);
            CmbMonth.SelectedIndex = -1;
            c1FlexGrid1.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, c1FlexGrid1.Rows.Count, c1FlexGrid1.Cols.Count);

            //c1FlexGrid1.Rows.Count = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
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

        private void FrmWagesRegister_Load(object sender, EventArgs e)
        {
            c1FlexGrid1.Cols.Count = 17;
            //c1FlexGrid1[0, 1] = "Employee Code";
            //c1FlexGrid1[0, 2] = "Name of the employee";
            //c1FlexGrid1[0, 3] = "Designation";
            //c1FlexGrid1[0, 4] = "Rate of Narmal Wages";
            //c1FlexGrid1[0, 5] = "Dearness Allowance";
            //c1FlexGrid1[0, 6] = "Total Wags";
            //c1FlexGrid1[0, 7] = "No.of days worked including paid holidays";
            //c1FlexGrid1[0, 8] = "No.of days of leave granted with wages";
            //c1FlexGrid1[0, 9] = "Earend wages";
            //c1FlexGrid1[0, 10] = "Total wages earned";
            //c1FlexGrid1[0, 11] = "Provident Fund";
            //c1FlexGrid1[0, 12] = "E.S.I.C";
            //c1FlexGrid1[0, 13] = "Advance Loan";
            //c1FlexGrid1[0, 14] = "Total Deduction";
            //c1FlexGrid1[0, 15] = "Net wages Paid";
            //c1FlexGrid1[0, 16] = "Date & Signature of Employee";
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtYear.Text = DateTime.Now.Year.ToString();
        }

        private void FrmWagesRegister_FormClosing(object sender, FormClosingEventArgs e)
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
    }
}
