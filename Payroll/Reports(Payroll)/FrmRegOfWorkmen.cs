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
    public partial class FrmRegOfWorkmen : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataSet DS = new DataSet();
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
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

        public FrmRegOfWorkmen()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 3;
            c1FlexGrid1.Rows.Fixed = 3;
            c1FlexGrid1.Cols.Count = 10;
            c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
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



            c1FlexGrid1[0, 1] = "Employee Code";
            c1FlexGrid1[0, 2] = "Name and address of the workman";
            c1FlexGrid1[0, 3] = "Designation of the workman";
            c1FlexGrid1[0, 4] = "Whether Temporary casual,badli,or Apprentice(other than those covered under the Apprentices Act 1961)";
            c1FlexGrid1[0, 5] = "Date of first entry into service";
            c1FlexGrid1[0, 6] = "Date on which he completed 480 days of Service";
            c1FlexGrid1[0, 7] = "Date On With Made Permanent";
            c1FlexGrid1[0, 8] = "Remarks";
            c1FlexGrid1[0, 9] = "signature of the workman with date (to attest the entries )";

            c1FlexGrid1[1, 1] = "Employee Code";
            c1FlexGrid1[1, 2] = "Name and address of the workman";
            c1FlexGrid1[1, 3] = "Designation of the workman";
            c1FlexGrid1[1, 4] = "Whether Temporary casual,badli,or Apprentice(other than those covered under the Apprentices Act 1961)";
            c1FlexGrid1[1, 5] = "Date of first entry into service";
            c1FlexGrid1[1, 6] = "Date on which he completed 480 days of Service";
            c1FlexGrid1[1, 7] = "Date On With Made Permanent";
            c1FlexGrid1[1, 8] = "Remarks";
            c1FlexGrid1[1, 9] = "signature of the workman with date (to attest the entries )";

            c1FlexGrid1[2, 1] = "1";
            c1FlexGrid1[2, 2] = "2";
            c1FlexGrid1[2, 3] = "3";
            c1FlexGrid1[2, 4] = "4";
            c1FlexGrid1[2, 5] = "5";
            c1FlexGrid1[2, 6] = "6";
            c1FlexGrid1[2, 7] = "7";
            c1FlexGrid1[2, 8] = "8";
            c1FlexGrid1[2, 9] = "9";

            c1FlexGrid1.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            c1FlexGrid1.Cols.Frozen = 1;

            dt.Rows.Clear();
            dt = BL.SelectRegOfWorkMen();
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    c1FlexGrid1.Rows.Add();
                   // c1FlexGrid1[i + 3, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                    c1FlexGrid1[i + 3, 1] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                    c1FlexGrid1[i + 3, 2] = dt.Rows[i]["EmployeeNameWithAddress"].ToString();
                    c1FlexGrid1[i + 3, 3] = dt.Rows[i]["DesignationName"].ToString();
                    c1FlexGrid1[i + 3, 5] =Convert.ToDateTime(dt.Rows[i]["DateOfJoin"]).ToString("dd/MM/yyyy");
                    DateTime dt1 = new DateTime();
                    DateTime dt2 = new DateTime();

                    dt1 = Convert.ToDateTime(dt.Rows[i]["DateOfJoin"]);
                    dt2 = SW.SWDateNow();
                    TimeSpan Ts = (dt2 - dt1);
                    double days = Ts.Days;
                    if (days >= 480)
                    {
                        c1FlexGrid1[i + 3, 6] =Convert.ToDateTime(dt.Rows[i]["Date480Days"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        c1FlexGrid1[i + 3, 6] = "";
                    }
                    if ((dt.Rows[i]["DateOfConfirm"]).ToString() == "" || (dt.Rows[i]["DateOfConfirm"]) == DBNull.Value)
                    {
                        c1FlexGrid1[i + 3, 7] = "";
                    }
                    else if (Convert.ToDateTime(dt.Rows[i]["DateOfConfirm"]).ToString("dd/MM/yyyy") == "01/01/1900")
                    {
                        c1FlexGrid1[i + 3, 7] = "";
                    }
                    else
                    {
                        c1FlexGrid1[i+3, 7] = Convert.ToDateTime(dt.Rows[i]["DateOfConfirm"]).ToString("dd/MM/yyyy");
                    }
                }
            }
            c1FlexGrid1.Cols[3].Width = 100;
            c1FlexGrid1.Cols[4].Width=125;
            c1FlexGrid1.Cols[5].Width = 125;
            c1FlexGrid1.Cols[6].Width = 200;
            c1FlexGrid1.Cols[7].Width = 200;
            c1FlexGrid1.Cols[8].Width = 130;
            c1FlexGrid1.Cols[9].Width = 200;

            //c1FlexGrid1.AutoSizeCols();
            SW.SWRowHeaderNocomp(c1FlexGrid1);
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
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

        private void FrmRegOfWorkmen_FormClosing(object sender, FormClosingEventArgs e)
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
