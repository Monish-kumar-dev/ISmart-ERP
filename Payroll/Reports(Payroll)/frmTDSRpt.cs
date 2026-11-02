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
    public partial class frmTDSRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
       
        System.Data.DataTable dt = new System.Data.DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        public frmTDSRpt()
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
            //txtYear.Text = SW.SWDateNow().ToString("yyyy");
        }


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                //case "EmployeeMaster":
                //    SW.SWComSearch("Select distinct a.EmployeeCode,b.EmployeeName  From Tbl_SalaryManualamount a,Tbl_EmployeeMaster b,Tbl_PayElementMaster c,Tbl_LocationMaster d  Where  a.EmployeeCode=b.EmployeeCode and a.ElementCode=c.ElementCode and a.locationcode=d.locationcode and b.WorkingStatus='Active' and c.Description='" + CmbProcessType.Text + "'", "EmployeeMaster", "a.EmployeeCode", "b.EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;

                case "EmployeeMaster":
                   // string str1 = "Select distinct a.EmployeeCode,b.EmployeeName  From Tbl_SalaryManualamount a,Tbl_EmployeeMaster b,Tbl_PayElementMaster c,Tbl_Location d  Where  a.EmployeeCode=b.EmployeeCode and a.ElementCode=c.ElementCode and a.locationcode=d.locationcode and b.WorkingStatus='Active'";
                    string str1 = "Select distinct a.EmployeeCode,b.EmployeeName  From Tbl_SalaryManualamount a,Tbl_EmployeeMaster b,Tbl_PayElementMaster c,Tbl_Location d  Where  a.EmployeeCode=b.SwapCardNo and a.ElementCode=c.ElementCode and a.locationcode=d.locationcode and b.WorkingStatus='Active'";

                    if (CmbMonth.Text != "")
                    {
                        str1 = str1 + " " + "and" + " " + "a.PMonth=" + "'" + CmbMonth.Text + "'";
                    }
                    if (TxtYear.Text != "")
                    {
                        str1 = str1 + " " + "and" + " " + "a.PYear=" + "'" + TxtYear.Text + "'";
                    }
                    if (CmbProcessType.Text != "")
                    {
                        str1 = str1 + " " + "and" + " " + "c.Description=" + "'" + CmbProcessType.Text + "'";
                    }
                    if (TxtEmpCode.Text != "")
                    {
                        str1 = str1 + " " + "and" + " " + "a.EmployeeCode=" + "'" + TxtEmpCode.Text + "'";
                    }
                    SW.SWComSearch(str1, "EmployeeMaster", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

              
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "EmployeeMaster":
                    TxtEmpCode.Text = FrmView.listvar;
                    TxtEmpName.Text = FrmView.ListSubVar;
                    break;

            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtYear.Text != "" && CmbMonth.Text != "")
                {
                    this.Cursor = Cursors.WaitCursor;
                    LoadReport();
                    this.Cursor = Cursors.Default;
                }
                else
                {
                    MessageBox.Show("Select Month & Year");
                }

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
                GrdPayMode.Cols = 10;
                GrdPayMode.Rows = 1;
                DataTable dt = new DataTable();

                DataTable DtPay1 = new DataTable();

                dt = BL.TDSReport("Process", CmbMonth.Text, TxtYear.Text, CmbProcessType.Text, TxtEmpCode.Text);


                if (dt.Rows.Count > 0)
                {
                    GrdPayMode.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdPayMode.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdPayMode.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            
                    GrdPayMode.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdPayMode.AllowDragging = AllowDraggingEnum.Both;

                    GrdPayMode.AllowFreezing = AllowFreezingEnum.Both;

                    GrdPayMode[0, 0] = "SI No";
                    GrdPayMode[0, 1] = "Employee Category";
                    GrdPayMode[0, 2] = "Employee Code";
                    GrdPayMode[0, 3] = "Employee Name";
                    GrdPayMode[0, 4] = "Department Code";
                    GrdPayMode[0, 5] = "Department Name";
                    GrdPayMode[0, 6] = "Description";
                    GrdPayMode[0, 7] = "Amount";
                    GrdPayMode[0, 8] = "Month";
                    GrdPayMode[0, 9] = "Year";

                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdPayMode.Rows = GrdPayMode.Rows + 1;

                        GrdPayMode[GrdPayMode.Rows - 1, 0] = i + 1;
                        GrdPayMode[GrdPayMode.Rows - 1, 1] = dt.Rows[i]["EmployeeCategory"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 2] = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 3] = dt.Rows[i]["EmployeeName"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 4] = dt.Rows[i]["DepartmentCode"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 5] = dt.Rows[i]["DepartmentName"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 6] = dt.Rows[i]["Description"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 7] = dt.Rows[i]["Amount"].ToString();
                      
                        GrdPayMode[GrdPayMode.Rows - 1, 8] = dt.Rows[i]["PMonth"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 9] = dt.Rows[i]["PYear"].ToString();
                       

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
            CmbMonth.SelectedIndex = -1;
            CmbProcessType.SelectedIndex = -1;
            TxtEmpCode.Clear();
            TxtEmpName.Clear();
            //txtYear.Text = SW.SWDateNow().ToString("yyyy");
            //txtYear.Clear();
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
                    this.Hide();
                }
                else
                {
                    e.Cancel = true;
                }
            }
            else
            {
                e.Cancel = true;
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

        private void CmbProcessType_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void TxtEmpCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EmployeeMaster");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSREPORT");
            FrmV.ShowDialog(this);
        }

        private void TxtEmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EmployeeMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSREPORT");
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

        private void TxtEmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EmployeeMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSREPORT");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }


    }
}
