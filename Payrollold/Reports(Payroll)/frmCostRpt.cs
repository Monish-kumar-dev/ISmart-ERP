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
using System.Globalization;
namespace SWOT_MFG
{
    public partial class FrmSalaryComparisionReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
       
        System.Data.DataTable dt = new System.Data.DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        public FrmSalaryComparisionReport()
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
        }


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "EmployeeMaster":
                    SW.SWComSearch("Select distinct a.EmployeeCode,b.EmployeeName  From Tbl_SalaryManualamount a,Tbl_EmployeeMaster b,Tbl_PayElementMaster c,Tbl_LocationMaster d  Where  a.EmployeeCode=b.EmployeeCode and a.ElementCode=c.ElementCode and a.locationcode=d.locationcode and b.WorkingStatus='Active' ", "EmployeeMaster", "a.EmployeeCode", "b.EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                if (checkBox1.Checked == false)
                {
                    this.Cursor = Cursors.WaitCursor;
                    LoadReport();
                    this.Cursor = Cursors.Default;
                }
                else
                {
                    this.Cursor = Cursors.WaitCursor;
                    LoadReport1();
                    this.Cursor = Cursors.Default;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void LoadReport1()
        {
            try
            {
                c1FlexGridClassic1.Cols = 8;
                c1FlexGridClassic1.Rows = 1;
                DataSet dt = new DataSet();
                DataTable DtPay1 = new DataTable();
                DataTable DtPay2 = new DataTable();
                int CurrentRow = GrdPayMode.Row;
                string Emp = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "IDCardNo", Convert.ToString(GrdPayMode[CurrentRow, 1]));
                dt = BL.CostReportEmp("Element", CmbMonth.SelectedIndex + 1, TxtYear.Text,Emp);

                if (dt.Tables[0].Rows.Count > 0)
                {
                    c1FlexGridClassic1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    c1FlexGridClassic1.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, c1FlexGridClassic1.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                    c1FlexGridClassic1.AllowMerging = AllowMergingEnum.RestrictCols;
                    c1FlexGridClassic1.AllowDragging = AllowDraggingEnum.Both;

                    GrdPayMode.AllowFreezing = AllowFreezingEnum.Both;

                    c1FlexGridClassic1[0, 0] = "SI No";
                    c1FlexGridClassic1[0, 1] = "Employee Name";
                    c1FlexGridClassic1[0, 2] = "Element";
                    c1FlexGridClassic1[0, 3] = new DateTime(2015, CmbMonth.SelectedIndex, 1).ToString("MMM", CultureInfo.CreateSpecificCulture("es")).ToUpper() + " - Earnings Amount";
                    c1FlexGridClassic1[0, 4] = new DateTime(2015, CmbMonth.SelectedIndex, 1).ToString("MMM", CultureInfo.CreateSpecificCulture("es")).ToUpper() + " - Actual Amount";
                    c1FlexGridClassic1[0, 5] = CmbMonth.Text + " - Earnings Amount";
                    c1FlexGridClassic1[0, 6] = CmbMonth.Text + " - Actual Amount";
                    c1FlexGridClassic1[0, 7] = "Differance";
                    DtPay1 = dt.Tables[1].Copy();
                    DtPay2 = dt.Tables[2].Copy();

                    for (int i = 0; i < dt.Tables[0].Rows.Count; i++)
                    {
                        c1FlexGridClassic1.Rows = c1FlexGridClassic1.Rows + 1;
                        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 0] = i + 1;
                        GrdPayMode[GrdPayMode.Rows - 1, 1] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Emp);
                        c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 2] = dt.Tables[0].Rows[i]["ElementCode"].ToString();



                        var Results1 = from row in DtPay1.AsEnumerable()
                                       where ((row.Field<string>("ElementCode") == Convert.ToString(c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 2])))
                                           select row;
                         DataTable Found1 = new DataTable();
                            if (Results1.Any())
                            {
                                Found1 = Results1.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                               c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 3] = Found1.Rows[0]["EarningsAmount"];
                               c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 4] = Found1.Rows[0]["ActualAmount"];
                            }
                            else
                            {
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 3] = 0.00;
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 4] =0.00;
                            }
                            Found1.Rows.Clear();
                        //}

                            var Results2 = from row in DtPay2.AsEnumerable()
                                           where ((row.Field<string>("ElementCode") == Convert.ToString(c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 2])))
                                           select row;
                            DataTable Found2 = new DataTable();
                            if (Results2.Any())
                            {
                                Found2 = Results2.CopyToDataTable();
                            }
                            if (Found2.Rows.Count > 0)
                            {
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 5] = Found2.Rows[0]["EarningsAmount"];
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 6] = Found2.Rows[0]["ActualAmount"];
                            }
                            else
                            {
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 5] = 0.00;
                                c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 6] = 0.00;
                            }
                            Found2.Rows.Clear();



                            c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 7] = Convert.ToDouble(c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 6]) - Convert.ToDouble(c1FlexGridClassic1[c1FlexGridClassic1.Rows - 1, 4]);


                    }
                }
                c1FlexGridClassic1.AutoSizeCols();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void showSelectedButton_Click(object sender, System.EventArgs e)
        {
            int selectedIndex = CmbMonth.SelectedIndex;
            Object selectedItem = CmbMonth.SelectedItem;
        }
        public void LoadReport()
        {
            try
            {
                GrdPayMode.Cols = 9;
                GrdPayMode.Rows = 1;
                DataTable dt = new DataTable();
                DataTable DtPay1 = new DataTable();
                dt = BL.CostReport("Process", CmbMonth.SelectedIndex + 1, TxtYear.Text, "");
                if (dt.Rows.Count > 0)
                {
                    GrdPayMode.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdPayMode.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdPayMode.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);

                    GrdPayMode.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdPayMode.AllowDragging = AllowDraggingEnum.Both;

                    GrdPayMode.AllowFreezing = AllowFreezingEnum.Both;
                    int selectedIndex = CmbMonth.SelectedIndex;
                    Object selectedItem = CmbMonth.SelectedItem;
                   
                    GrdPayMode[0, 0] = "SI No";
                    GrdPayMode[0, 1] = "Employee ID";
                    GrdPayMode[0, 2] = "Employee Name";
                    GrdPayMode[0, 3] = "Account";
                    GrdPayMode[0, 4] = "IFSC Code";
                    GrdPayMode[0, 5] = "Code";
                    GrdPayMode[0, 6] = new DateTime(2015, CmbMonth.SelectedIndex, 1).ToString("MMM", CultureInfo.CreateSpecificCulture("es")).ToUpper();
                    GrdPayMode[0, 7] = CmbMonth.Text;
                    GrdPayMode[0, 8] = "Differance";


                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdPayMode.Rows = GrdPayMode.Rows + 1;

                        GrdPayMode[GrdPayMode.Rows - 1, 0] = i + 1;
                        GrdPayMode[GrdPayMode.Rows - 1, 1] = dt.Rows[i]["IDCardNo"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 3] = dt.Rows[i]["SalaryACNo"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 4] = dt.Rows[i]["IFSCNo"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 5] = "02";
                        GrdPayMode[GrdPayMode.Rows - 1, 6] = dt.Rows[i]["ActualAmount"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 7] = dt.Rows[i]["ActualAmount1"].ToString();
                        GrdPayMode[GrdPayMode.Rows - 1, 8] = dt.Rows[i]["Diff"].ToString();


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
            TxtEmpCode.Clear();
            TxtEmpName.Clear();
           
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

        private void GrdPayMode_Click(object sender, EventArgs e)
        {

        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked == false)
            {
                GrdPayMode.Visible = true;
                c1FlexGridClassic1.Visible = false;
                GrdPayMode.BringToFront();
                c1FlexGridClassic1.SendToBack();
            }
            else
            {
                GrdPayMode.SendToBack();
                c1FlexGridClassic1.BringToFront();
            }
        }

        private void TxtEmpCode_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtEmpCode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtEmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtEmpCode_DoubleClick_1(object sender, EventArgs e)
        {
            Callsearch("EmployeeMaster");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryComparisionReport");
            FrmV.ShowDialog(this);
        }

        private void c1FlexGridClassic1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Delete || e.KeyCode == Keys.Back)
            {
                LoadReport();
                //GrdPayMode.Visible = true;
                c1FlexGridClassic1.SendToBack();
                GrdPayMode.BringToFront();
            }
        }

        private void GrdPayMode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space)
            {
                LoadReport1();
                GrdPayMode.SendToBack();
                c1FlexGridClassic1.BringToFront();
            }
        }

       

    }
}
