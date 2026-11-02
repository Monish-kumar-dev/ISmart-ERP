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
    public partial class OTAllocationRpt : Form
    {
        SWOTCommon SW=new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable DtDatas = new DataTable();

        DataTable DtAllocatetmp = new DataTable();
        System.Data.DataTable DtDataSelect = new System.Data.DataTable();

        public OTAllocationRpt()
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
            CmbPrint.SelectedIndex = 0;
            comboBox1.SelectedIndex = 0;
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            
            filter();
        }
        private void filter()
        {
            TxtSempname.ForeColor = Color.Gray;
            TxtSempname.Text = "Press F1 For Choose";
            this.TxtSempname.Leave += new System.EventHandler(this.TxtSempname_Leave);
            this.TxtSempname.Enter += new System.EventHandler(this.TxtSempname_Enter);
            TxtsDeptName.ForeColor = Color.Gray;
            TxtsDeptName.Text = "Press F1 For Choose";
            this.TxtsDeptName.Leave += new System.EventHandler(this.TxtsDeptName_Leave);
            this.TxtsDeptName.Enter += new System.EventHandler(this.TxtsDeptName_Enter);
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Department":
                    if (TxtsEmpCode.Text == "")
                    {
                        //SW.SWComSearch("select distinct b.DepartmentCode,a.Department from Tbl_OTAllocation A,Tbl_DepartmentMaster B where a.Department=b.DepartmentName and a.TDate BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ", "Department", "b.DepartmentCode", "a.Department", this, "WHERE", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct a.Department,b.DepartmentName from Tbl_OTAllocation A,Tbl_DepartmentMaster B where a.Department=b.DepartmentCode and a.TDate BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ", "Department", "a.Department", "b.DepartmentName", this, "WHERE", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        //SW.SWComSearch("select distinct b.DepartmentCode,a.Department from Tbl_OTAllocation A,Tbl_DepartmentMaster B where a.Department=b.DepartmentName and a.EmpCode='" + TxtsEmpCode.Text + "' and a.TDate BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ", "Department", "b.DepartmentCode", "a.Department", this, "WHERE", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct a.Department,b.DepartmentName from Tbl_OTAllocation A,Tbl_DepartmentMaster B where a.Department=b.DepartmentCode and a.EmpCode='" + TxtsEmpCode.Text + "' and a.TDate BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ", "Department", "a.Department", "b.DepartmentName", this, "WHERE", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
                case "Employee":
                    if (TxtsDeptName.Text == "Press F1 For Choose")
                    {
                        //SW.SWComSearch("select distinct a.EmpCode,b.EmployeeName From Tbl_OTAllocation a,Tbl_EmployeeMaster b where a.EmpCode=b.EmployeeCode and a.TDate BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'"+ TxtTo.Text + "', 103)", "Employee", "a.EmpCode", "b.EmployeeName", this, "WHERE", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct a.EmpCode,b.EmployeeName From Tbl_OTAllocation a,Tbl_EmployeeMaster b where a.EmpCode=b.SwapCardNo and a.TDate BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103)", "Employee", "a.EmpCode", "b.EmployeeName", this, "WHERE", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                  
                    }
                    else
                    {
                       // SW.SWComSearch("select distinct a.EmpCode,b.EmployeeName From Tbl_OTAllocation a,Tbl_EmployeeMaster b where a.EmpCode=b.EmployeeCode and a.Department='" + TxtsDeptCode.Text + "' and a.TDate BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ", "Employee", "a.EmpCode", "b.EmployeeName", this, "WHERE", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct a.EmpCode,b.EmployeeName From Tbl_OTAllocation a,Tbl_EmployeeMaster b where a.EmpCode=b.SwapCardNo and a.Department='" + TxtsDeptCode.Text + "' and a.TDate BETWEEN CONVERT(Datetime,'" + TxtFrom.Text + "', 103) and CONVERT(DATETIME,'" + TxtTo.Text + "', 103) ", "Employee", "a.EmpCode", "b.EmployeeName", this, "WHERE", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                   
                    }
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
                case "Department":
                    TxtsDeptCode.Text = FrmView.listvar;
                    TxtsDeptName.Text = FrmView.ListSubVar;
                    TxtsDeptName.ForeColor = Color.Black;
                    break;

                case "Employee":
                    TxtsEmpCode.Text = FrmView.listvar;
                    TxtSempname.Text = FrmView.ListSubVar;
                    TxtSempname.ForeColor = Color.Black;
                    break;


                  
                 
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emt();
            if (SW.ValidateForm(this))
            {
                if (comboBox1.Text == "Detailed")
                {
                    FlxGrdSalaryProcess.Cols[3].Visible = true;
                    FlxGrdSalaryProcess.Cols[5].Visible = true;
                    FlxGrdSalaryProcess.Cols[6].Visible = true;
                    DtDatas = new DataTable();
                    FlxGrdSalaryProcess.Rows.Count = 1;
                    DtDataSelect = BL.OTAllocationRptSelect(CmbCategory.Text, "", TxtsDeptCode.Text, TxtsEmpCode.Text, TxtFrom.Text, TxtTo.Text, "", "Process");


                    if (DtDataSelect.Rows.Count > 0)
                    {
                        if (DtDataSelect.Rows.Count > 0)
                        {


                            for (int i = 0; i < DtDataSelect.Rows.Count; i++)
                            {
                                FlxGrdSalaryProcess.Rows.Add();
                                FlxGrdSalaryProcess[i + 1, 1] = DtDataSelect.Rows[i]["EmpCode"].ToString();

                                FlxGrdSalaryProcess[i + 1, 2] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", DtDataSelect.Rows[i]["EmpCode"].ToString());
                                FlxGrdSalaryProcess[i + 1, 3] = Convert.ToDateTime(DtDataSelect.Rows[i]["TDate"].ToString()).ToString("dd/MM/yyyy");
                                FlxGrdSalaryProcess[i + 1, 4] = DtDataSelect.Rows[i]["EstimationHrs"].ToString();
                                FlxGrdSalaryProcess[i + 1, 5] = DtDataSelect.Rows[i]["InTime"].ToString();
                                FlxGrdSalaryProcess[i + 1, 6] = DtDataSelect.Rows[i]["OutTime"].ToString();
                              //  FlxGrdSalaryProcess[i + 1, 7] = DtDataSelect.Rows[i]["WorkingHrs"].ToString();
                                FlxGrdSalaryProcess[i + 1, 8] = DtDataSelect.Rows[i]["ActulOT"].ToString();
                                FlxGrdSalaryProcess[i + 1, 9] = DtDataSelect.Rows[i]["AllottedOT"].ToString();

                            }
                            SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                        }

                        subtotal1();
                    }
                    sShow();
                }
                else
                {
                   FlxGrdSalaryProcess.Cols[3].Visible = false;
                   FlxGrdSalaryProcess.Cols[5].Visible = false;
                   FlxGrdSalaryProcess.Cols[6].Visible = false;
                    DtDatas = new DataTable();
                    FlxGrdSalaryProcess.Rows.Count = 1;
                    DtDataSelect = BL.OTAllocationRptSelect(CmbCategory.Text, "", TxtsDeptName.Text, TxtsEmpCode.Text, TxtFrom.Text, TxtTo.Text, "", "ProcessCumulative");


                    if (DtDataSelect.Rows.Count > 0)
                    {
                        if (DtDataSelect.Rows.Count > 0)
                        {


                            for (int i = 0; i < DtDataSelect.Rows.Count; i++)
                            {
                                FlxGrdSalaryProcess.Rows.Add();
                                FlxGrdSalaryProcess[i + 1, 1] = DtDataSelect.Rows[i]["EmpCode"].ToString();

                                FlxGrdSalaryProcess[i + 1, 2] = DtDataSelect.Rows[i]["EmployeeName"].ToString();
                                    //SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", DtDataSelect.Rows[i]["EmpCode"].ToString());
                                //FlxGrdSalaryProcess[i + 1, 3] = Convert.ToDateTime(DtDataSelect.Rows[i]["TDate"].ToString()).ToString("dd/MM/yyyy");
                                FlxGrdSalaryProcess[i + 1, 4] = DtDataSelect.Rows[i]["EstimationHrs"].ToString();
                                //FlxGrdSalaryProcess[i + 1, 5] = DtDataSelect.Rows[i]["InTime"].ToString();
                                //FlxGrdSalaryProcess[i + 1, 6] = DtDataSelect.Rows[i]["OutTime"].ToString();
                                FlxGrdSalaryProcess[i + 1, 7] = DtDataSelect.Rows[i]["WorkingHrs"].ToString();
                                FlxGrdSalaryProcess[i + 1, 8] = DtDataSelect.Rows[i]["ActulOT"].ToString();
                                FlxGrdSalaryProcess[i + 1, 9] = DtDataSelect.Rows[i]["AllottedOT"].ToString();

                            }
                            SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                        }

                        subtotal();
                    }
                    sShow();
                }
               
            }
               
           

           
        }



        private void subtotal()
        {
            FlxGrdSalaryProcess.Subtotal(AggregateEnum.Clear);
            FlxGrdSalaryProcess.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 4, "OT Estimate");
            FlxGrdSalaryProcess.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 7, "Working Hours");
            FlxGrdSalaryProcess.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Actual OT");
            FlxGrdSalaryProcess.Subtotal(AggregateEnum.Sum, 0, -1, 9, "Allotted OT Hrs");
        }

        private void subtotal1()
        {
            //FlxGrdSalaryProcess.Subtotal(AggregateEnum.Clear);
            //FlxGrdSalaryProcess.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 4, "OT Estimate");
            //FlxGrdSalaryProcess.Subtotal(C1.Win.C1FlexGrid.AggregateEnum.Sum, 0, -1, 7, "Working Hours");
            //FlxGrdSalaryProcess.Subtotal(AggregateEnum.Sum, 0, -1, 8, "Actual OT");
            FlxGrdSalaryProcess.Subtotal(AggregateEnum.Sum, 0, -1, 9, "Allotted OT Hrs");
        }
                //department check added//
     
        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    FlxGrdSalaryProcess.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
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
           
                Callsearch("Department");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTAllocationRpt");
                FrmV.ShowDialog(this);
           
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
            CmbCategory.SelectedIndex = -1;
            CmbPrint.SelectedIndex = 0;
            comboBox1.SelectedIndex = -1;
            TxtsEmpCode.Clear();
            TxtSempname.Clear();
            TxtsDeptCode.Clear();
            TxtsDeptName.Clear();
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            FlxGrdSalaryProcess.Rows.Count = 1;
            comboBox1.SelectedIndex = 0;
            filter();
        }

       

        private void TxtDeptName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDeptName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

       

       
        private void CmbCategory_Enter(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            CmbCategory.Items.Clear();
            dt = BL.OTAllocationRptSelect("", "", "", "", "", "", "", "SelectLocation");
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                CmbCategory.Items.Add(dt.Rows[i]["LocationName"].ToString());
            }
        }

        private void TxtSempname_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Employee");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTAllocationRpt");
            FrmV.ShowDialog(this);
        }

        private void TxtsDeptName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Department");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTAllocationRpt");
            FrmV.ShowDialog(this);
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
               
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
               
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
              
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
               
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSempname_DragDrop(object sender, DragEventArgs e)
        {

        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text.Length == 10)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("From Date Should be Within the Accounting Year", SW.strCompanyName);
                            TxtFrom.Clear();
                        }
                        else
                        {

                            //FillGrid();
                        }
                    }
                }
            }
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (TxtTo.Text.Length == 10)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                        //else
                        //{

                        //    FillGrid();
                        //}
                    }
                }
            }
        }

        private void OTAllocationRpt_FormClosing(object sender, FormClosingEventArgs e)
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
                    Environment.Exit(0);
                }
                //SW.SetFunctionalrights("HR", "OT Allocation");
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

        private void TxtSempname_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTAllocationRpt");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSempname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTAllocationRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                   
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsDeptName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTAllocationRpt");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsDeptName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTAllocationRpt");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsDeptName_Enter(object sender, EventArgs e)
        {
            if (TxtsDeptName.Text == "Press F1 For Choose")
            {
                TxtsDeptName.Text = "";
                TxtsDeptName.ForeColor = Color.Gray;
            } 
        }

        private void TxtsDeptName_Leave(object sender, EventArgs e)
        {
          
            if (TxtsDeptName.Text.Length == 0)
            {
                TxtsDeptName.Text = "Press F1 For Choose";
                TxtsDeptName.ForeColor = Color.Gray;

            }
        }

        private void TxtSempname_Enter(object sender, EventArgs e)
        {
            if (TxtSempname.Text == "Press F1 For Choose")
            {
                TxtSempname.Text = "";
                TxtSempname.ForeColor = Color.Gray;
            }
        }

        private void TxtSempname_Leave(object sender, EventArgs e)
        {
            if (TxtSempname.Text.Length == 0)
            {
                TxtSempname.Text = "Press F1 For Choose";
                TxtSempname.ForeColor = Color.Gray;

            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP5.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }


        private void Emt()
        {
            if (TxtsDeptName.Text == "Press F1 For Choose")
            {
               TxtsDeptCode.Text = "";
            }
            if (TxtSempname.Text == "Press F1 For Choose")
            {
                TxtsEmpCode.Text = "";
            }
        }

        private void sShow()
        {
            if (TxtSempname.Text == "")
            {
                TxtSempname.ForeColor = Color.Gray;
                TxtSempname.Text = "Press F1 For Choose";
                this.TxtSempname.Leave += new System.EventHandler(this.TxtSempname_Leave);
                this.TxtSempname.Enter += new System.EventHandler(this.TxtSempname_Enter);
            }
            if (TxtsDeptName.Text == "")
            {
                TxtsDeptName.ForeColor = Color.Gray;
                TxtsDeptName.Text = "Press F1 For Choose";
                this.TxtsDeptName.Leave += new System.EventHandler(this.TxtsDeptName_Leave);
                this.TxtsDeptName.Enter += new System.EventHandler(this.TxtsDeptName_Enter);
            }
        }
    }
}
