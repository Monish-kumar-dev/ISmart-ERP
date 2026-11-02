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
    public partial class Form9Rpt : Form
    {
        public Form9Rpt()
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

        private void Form9Rpt_Load(object sender, EventArgs e)
        {
            c1FlexGrid1[0, 1] = "Employee Id";
            c1FlexGrid1[0, 2] = "Account No";
            c1FlexGrid1[0, 3] = "NAME OF THE EMPLOYEE";
            c1FlexGrid1[0, 4] = "Father's Name";
            c1FlexGrid1[0, 5] = "Date of  Birth";
            c1FlexGrid1[0, 6] = "Sex";
            c1FlexGrid1[0, 7] = "Date of joining the Provident Fund";
            c1FlexGrid1[0, 8] = "Total period of previous service [excluding periods of breaks] as on the date of joining the fund";
            c1FlexGrid1[0, 9] = "Date of joining the pension Scheme ";
            c1FlexGrid1[0, 10] = "Date of reason for leaving service";

            c1FlexGrid1[0, 11] = "Remarks & Initials on settlement EPF/EPS/DLI";
            c1FlexGrid1[0, 12] = "Remarks & Initials on settlement EPF/EPS/DLI";
            c1FlexGrid1[0, 13] = "Remarks & Initials on settlement EPF/EPS/DLI";
            c1FlexGrid1[0, 14] = "Remarks & Initials on settlement EPF/EPS/DLI";

            for (int i = 1; i < c1FlexGrid1.Cols.Count - 4; i++)
            {
                c1FlexGrid1[1, i] = i;
            }
            c1FlexGrid1[1, 11] = "DC";
            c1FlexGrid1[1, 12] = "SS";
            c1FlexGrid1[1, 13] = "AAO";
            c1FlexGrid1[1, 14] = "AC";
            c1FlexGrid1.Rows[0].AllowMerging = true;
            c1FlexGrid1.Rows[1].AllowMerging = true;
            c1FlexGrid1.Cols[11].AllowMerging = true;
            c1FlexGrid1.Cols[12].AllowMerging = true;
            c1FlexGrid1.Cols[13].AllowMerging = true;
            c1FlexGrid1.Cols[14].AllowMerging = true;


            c1FlexGrid1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            DataTable DtAll = new DataTable();
            c1FlexGrid1.Cols.Frozen = 3;
            DtAll = BL.SelectForm9Pf("");
            if (DtAll.Rows.Count > 0)
            {
                for (int i = 0; i < DtAll.Rows.Count; i++)
                {
                    c1FlexGrid1.Rows.Add();
                  //  c1FlexGrid1[i + 2, 1] = DtAll.Rows[i]["EmployeeCode"].ToString();
                    c1FlexGrid1[i + 2, 1] = SW.SWGet_Name("SwapCardNo","Tbl_EmployeeMaster", "EmployeeCode", DtAll.Rows[i]["EmployeeCode"].ToString());
                    c1FlexGrid1[i + 2, 2] = DtAll.Rows[i]["IncNo"].ToString();
                    c1FlexGrid1[i + 2, 3] = DtAll.Rows[i]["EmployeeName"].ToString();
                    c1FlexGrid1[i + 2, 4] = DtAll.Rows[i]["SpouseName"].ToString();
                    c1FlexGrid1[i + 2, 5] =Convert.ToDateTime(DtAll.Rows[i]["DateOfBirth"]).ToString("dd/MM/yyyy");
                    c1FlexGrid1[i + 2, 6] = DtAll.Rows[i]["Gender"].ToString();
                    c1FlexGrid1[i + 2, 7] =Convert.ToDateTime(DtAll.Rows[i]["DateOfJoin"]).ToString("dd/MM/yyyy");
                    c1FlexGrid1[i + 2, 8] = DtAll.Rows[i]["PreviousExperiencedYear"].ToString();
                }
            }
            c1FlexGrid1.AutoSizeCols();
            SWRowHeaderNoComp(c1FlexGrid1);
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
        private void btnRefresh_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 2;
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

        private void Form9Rpt_FormClosing(object sender, FormClosingEventArgs e)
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
