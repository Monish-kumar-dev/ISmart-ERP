using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using C1.Win.C1FlexGrid;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmPayElementMappingRpt : Form
    {
        SWOTCommon SW=new SWOTCommon();
        Blayer BL = new Blayer();
        string StrAction = "";
        DataTable dt = new DataTable();
        System.Data.DataTable DtDataSelect = new System.Data.DataTable();

        public FrmPayElementMappingRpt()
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
                SqlDataReader TheReader;
                SqlConnection con;
                SqlCommand cmd;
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
        private void SalaryProcessRpt_Load(object sender, EventArgs e)
        {
           
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
              

                case "EmployeeCode":
                    //string Str = "select distinct a.EmployeeCode,b.EmployeeName From Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode";
                    //SW.SWComSearch(Str, "EmployeeCode", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    string Str = "select distinct b.SwapCardNo,b.EmployeeName From Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode";
                    SW.SWComSearch(Str, "EmployeeCode", "b.SwapCardNo", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                  
                    break;
            }
        }

        private void CmbCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
               
                case "EmployeeCode":
                     TxtEmployeeCode.Text = FrmView.listvar;
                     TxtEmployeeName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (SW.ValidateForm(this))
            {
                if (TxtEmployeeCode.Text == "")
                {
                    dt = BL.PayElementMappingRpt1();
             
                }
                if (TxtEmployeeCode.Text != "")
                {
                    dt = BL.PayElementMappingRpt(TxtEmployeeCode.Text);
                }
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlxGrdSalaryProcess.DataSource = dt;
                       
                    }
                   
                }
                SW.SWRowHeaderNoComp(FlxGrdSalaryProcess);
            }
        }

        private void FlxGrdSalaryProcess_Click(object sender, EventArgs e)
        {

        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
             
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxGrdSalaryProcess.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            //}
        }

        private void button1_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlxGrdSalaryProcess.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlxGrdSalaryProcess.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void TxtDeptCode_DoubleClick(object sender, EventArgs e)
        {
           
        }


        private void TxtDeptCode_KeyDown(object sender, KeyEventArgs e)
        {
          
        }

        private void TxtDeptCode_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            FlxGrdSalaryProcess.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 1, FlxGrdSalaryProcess.Rows.Count, FlxGrdSalaryProcess.Cols.Count);
            DtDataSelect.Rows.Clear();
         //   CmbPrint.SelectedIndex = -1;
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
            FlxGrdSalaryProcess.Rows.Count = 1;
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtDeptName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDeptName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
           
            
        }

        private void TxtContractCode_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void TxtContractCode_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtContractCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void CmbEmpcat_SelectedIndexChanged(object sender, EventArgs e)
        {
           
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        private void TxtContractCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("EmployeeCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayEleRpt");
                FrmV.ShowDialog(this);
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                   
                        Callsearch("EmployeeCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayEleRpt");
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
               
                    Callsearch("EmployeeCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayEleRpt");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                
            }
            e.Handled = true;
        }

        private void GrpBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtContractName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtDeptName_TextChanged(object sender, EventArgs e)
        {

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void TxtDeptCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEmployeeName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEmployeeCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void SalaryProcessRpt_FormClosing(object sender, FormClosingEventArgs e)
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
            //e.Cancel = true;
            //this.Hide();
            e.Cancel = true;
            DialogResult result;
            result = MessageBox.Show("Do you want to Exit?", "", MessageBoxButtons.YesNo);
            if (result == DialogResult.Yes)
            {
                this.Hide();
            }

        }

        private void btnRefresh_Click_1(object sender, EventArgs e)
        {

            dt.Rows.Clear();
            dt.Clear();
            FlxGrdSalaryProcess.DataSource = null;
            TxtEmployeeCode.Clear();
            TxtEmployeeName.Clear();
        }
    }
}
