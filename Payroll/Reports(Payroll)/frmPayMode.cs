using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class frmPayMode : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
       
        System.Data.DataTable dt = new System.Data.DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;        
        public frmPayMode()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        private void frmPayMode_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWRowHeaderNoComp(GrdPayMode);

            SW.SetFunctionalrights("HR", "Pay Mode");
            txtYear.Text = SW.SWDateNow().ToString("yyyy");
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("HR", "Pay Mode");
                this.Cursor = Cursors.WaitCursor;
                LoadReport();
                this.Cursor = Cursors.Default;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void LoadReport()
        {
            try
            {
                GrdPayMode.Cols = 9;
                GrdPayMode.Rows = 1;
                DataTable dt = new DataTable();

                DataTable DtPay1 = new DataTable();

                dt = BL.PayMode("Process",cmbMonth.Text,txtYear.Text,CmbProcessType.Text);

                if (dt.Rows.Count > 0)
                {
                    GrdPayMode.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdPayMode.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdPayMode.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            
                    GrdPayMode.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdPayMode.AllowDragging = AllowDraggingEnum.Both;

                    GrdPayMode.AllowFreezing = AllowFreezingEnum.Both;

                    GrdPayMode[0, 0] = "SI No";
                    GrdPayMode[0, 1] = "Employee Code";
                    GrdPayMode[0, 2] = "Employee Name";
                    GrdPayMode[0, 3] = "Amount";
                    GrdPayMode[0, 4] = "Type";
                    GrdPayMode[0, 5] = "Bank Name";
                    GrdPayMode[0, 6] = "Salary ACNo";
                    GrdPayMode[0, 7] = "Unit";
                    GrdPayMode[0, 8] = "Status";
                   

                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdPayMode.Rows = GrdPayMode.Rows + 1;

                        GrdPayMode[GrdPayMode.Rows - 1, 0] = i + 1;
                        //GrdPayMode[GrdPayMode.Rows - 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 1] = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                        GrdPayMode[GrdPayMode.Rows - 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 3] = dt.Rows[i]["EarningsAmount"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 4] = dt.Rows[i]["Type"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 5] = dt.Rows[i]["BankName"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 6] = dt.Rows[i]["SalaryACNo"].ToString();
                      //  GrdPayMode[GrdPayMode.Rows - 1, 7] = dt.Rows[i]["Unit"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 7] = "";
                        GrdPayMode[GrdPayMode.Rows - 1, 8] = dt.Rows[i]["WorkingStatus"].ToString();
                       

                    }
                }
                GrdPayMode.AutoSizeCols();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            GrdPayMode.Cols = 9;
            GrdPayMode.Rows = 1;
            cmbMonth.SelectedIndex = -1;
            CmbProcessType.SelectedIndex = -1;
            txtYear.Text = SW.SWDateNow().ToString("yyyy");
            txtYear.Clear();
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPayMode.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void frmPayMode_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (e.CloseReason == CloseReason.UserClosing)
            {
                DialogResult result = MessageBox.Show("Do you want to exit?", "Dialog Title", MessageBoxButtons.YesNo);
                if (result == DialogResult.Yes)
                {
                    SW.SetFunctionalrights("HR", "Pay Mode");
                    this.Hide();
                }
                else
                {
                    SW.SetFunctionalrights("HR", "Pay Mode");
                    e.Cancel = true;
                }
            }
            else
            {
                e.Cancel = true;
                SW.SetFunctionalrights("HR", "Pay Mode");
            }
        }

        private void frmPayMode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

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
