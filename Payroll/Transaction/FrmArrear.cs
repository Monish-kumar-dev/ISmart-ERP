using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
 
using System.Data.SqlClient;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace SWOT_MFG
{
    public partial class FrmArrear : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;

        System.Data.DataTable dt = new System.Data.DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmArrear()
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

        private void FrmSalayProcess_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);

                SW.SWGridColor(GrdSSalaryProcess);
                SW.SWRowHeaderNo(GrdSSalaryProcess);
                SW.SetFunctionalrights("HR", "Arrear Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";
                ShowCurrentMonthYear();
                FillGrid();
                dt = BL.ArrearSalaryLocation("", "Selectlocation");
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    CmbCategory.Items.Add(dt.Rows[i]["LocationCode"].ToString());
                }
                int DefaultWidth = 1004, CurrentWidth1 = 0, CurrentWidth2 = 0, WidthDiff1 = 0, WidthDiff2 = 0;
                CurrentWidth1 = this.GrpBox1.Width;
                CurrentWidth2 = this.GrpBox3.Width;
                WidthDiff1 = CurrentWidth1 - DefaultWidth;
                WidthDiff2 = CurrentWidth2 - DefaultWidth;

                CmbCategory.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GetAllControls(Control container, int WidthDiff)
        {
            foreach (Control c in container.Controls)
            {
                GetAllControls(c, WidthDiff);
                if (c is System.Windows.Forms.TextBox || c is System.Windows.Forms.ComboBox || c is System.Windows.Forms.Label || c is System.Windows.Forms.Button || c is System.Windows.Forms.ProgressBar)
                {
                    System.Drawing.Point locationOnForm = c.Location;
                    c.Location = new System.Drawing.Point(locationOnForm.X + (WidthDiff / 2), locationOnForm.Y);
                }
            }
        }

        private void ShowCurrentMonthYear()
        {
            String sMonth = DateTime.Now.ToString("MM");
            String sYear = DateTime.Now.Year.ToString();
            TxtYear.Text = sYear;
            switch (sMonth)
            {
                case "01":
                    CmbMonth.SelectedIndex = 0;
                    break;
                case "02":
                    CmbMonth.SelectedIndex = 1;
                    break;
                case "03":
                    CmbMonth.SelectedIndex = 2;
                    break;
                case "04":
                    CmbMonth.SelectedIndex = 3;
                    break;
                case "05":
                    CmbMonth.SelectedIndex = 4;
                    break;
                case "06":
                    CmbMonth.SelectedIndex = 5;
                    break;
                case "07":
                    CmbMonth.SelectedIndex = 6;
                    break;
                case "08":
                    CmbMonth.SelectedIndex = 7;
                    break;
                case "09":
                    CmbMonth.SelectedIndex = 8;
                    break;
                case "10":
                    CmbMonth.SelectedIndex = 9;
                    break;
                case "11":
                    CmbMonth.SelectedIndex = 10;
                    break;
                case "12":
                    CmbMonth.SelectedIndex = 11;
                    break;
            }
        }

        private void ShowSalaryMonthYear()
        {
            String sMonth = DateTime.Now.ToString("MM");
            String sYear = DateTime.Now.Year.ToString();
            //TxtYear.Text = sYear;
            switch (sMonth)
            {
                case "01":
                    CmbSalaryMonth.SelectedIndex = 0;
                    break;
                case "02":
                    CmbSalaryMonth.SelectedIndex = 1;
                    break;
                case "03":
                    CmbSalaryMonth.SelectedIndex = 2;
                    break;
                case "04":
                    CmbSalaryMonth.SelectedIndex = 3;
                    break;
                case "05":
                    CmbSalaryMonth.SelectedIndex = 4;
                    break;
                case "06":
                    CmbSalaryMonth.SelectedIndex = 5;
                    break;
                case "07":
                    CmbSalaryMonth.SelectedIndex = 6;
                    break;
                case "08":
                    CmbSalaryMonth.SelectedIndex = 7;
                    break;
                case "09":
                    CmbSalaryMonth.SelectedIndex = 8;
                    break;
                case "10":
                    CmbSalaryMonth.SelectedIndex = 9;
                    break;
                case "11":
                    CmbSalaryMonth.SelectedIndex = 10;
                    break;
                case "12":
                    CmbSalaryMonth.SelectedIndex = 11;
                    break;
            }
        }

        private void FrmSalayProcess_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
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

        private void FrmSalayProcess_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Arrear Details");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }

        private void InsertTable(String Type)
        {
            System.Data.DataTable dt = new System.Data.DataTable();
            System.Data.DataTable DtData = new System.Data.DataTable();
            System.Data.DataTable DtAllocate = new System.Data.DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Category", typeof(String)));
            DtData.Columns.Add(new DataColumn("PMonth", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("PYear", typeof(int)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("GrossAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PFWages", typeof(Double)));

            DtData.Columns.Add(new DataColumn("OldBasic", typeof(Double)));
            DtData.Columns.Add(new DataColumn("NewBasic", typeof(Double)));
            DtData.Columns.Add(new DataColumn("BasicDiff", typeof(Double)));

            DtData.Columns.Add(new DataColumn("OldGrossSalary", typeof(Double)));
            DtData.Columns.Add(new DataColumn("NewGrossSalary", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SalaryDifference", typeof(Double)));

          
            DtData.Columns.Add(new DataColumn("PFDed", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ESIGross", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ESIDed", typeof(Double)));

            DtData.Columns.Add(new DataColumn("HraDiff", typeof(Double)));
            DtData.Columns.Add(new DataColumn("DaDiff", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ConveyDiff", typeof(Double)));
            DtData.Columns.Add(new DataColumn("TotalDeduction", typeof(Double)));
            DtData.Columns.Add(new DataColumn("NetAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("RoundAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));

            DtData.Columns.Add(new DataColumn("SpfWages", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SpfDeduct", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SpfMonDays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SpfPresentDays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SalaryMon", typeof(String)));

            DtData.Columns.Add(new DataColumn("OldDA", typeof(Double)));
            DtData.Columns.Add(new DataColumn("NewDA", typeof(Double)));
            DtData.Columns.Add(new DataColumn("DADiff", typeof(Double)));
            DtData.Columns.Add(new DataColumn("OldHRA", typeof(Double)));
            DtData.Columns.Add(new DataColumn("NewHRA", typeof(Double)));
            DtData.Columns.Add(new DataColumn("HRADiff", typeof(Double)));
            DtData.Columns.Add(new DataColumn("OldConv", typeof(Double)));
            DtData.Columns.Add(new DataColumn("NewConv", typeof(Double)));
            DtData.Columns.Add(new DataColumn("ConvDiff", typeof(Double)));
            DtData.Columns.Add(new DataColumn("OldAddPay", typeof(Double)));
            DtData.Columns.Add(new DataColumn("NewAddPay", typeof(Double)));
            DtData.Columns.Add(new DataColumn("AddPayDiff", typeof(Double)));


           
            dt = BL.ArrearProcess(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, Type, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
               
                SW.SetFunctionalrights("HR", "Arrear Details");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                SW.SWFormButtonStatus(this, "Save");
                CmbMonth.Enabled = true;
                CmbSalaryMonth.Enabled = true;
                CmbCategory.Enabled = true;
                CmbMonth.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                    //if (SW.ChkReverseDataThree("This Salary Process", "Tbl_SalaryProcessApproval", "PMonth", Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[1].Value), "PYear", Convert.ToString(GrdSalaryProcess.CurrentRow.Cells[2].Value), "Category", Convert.ToString(GrdSalaryProcess.CurrentRow.Cells[0].Value), "Approval") == false)
                    //{
                    //    return;
                    //}
                }

                if (SW.ValidateForm(this))
                {

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Arrear Details");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CmbMonth.Enabled = true;
                    CmbSalaryMonth.Enabled = true;
                    CmbCategory.Enabled = true;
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

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbMonth.Text != "")
                {
                    if (StrAction == "Save")
                    {
                      
                        if (SW.ChkRepeatDataThree("Tbl_SalaryArrear", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "Category", CmbCategory.Text) == false)
                        {
                            MessageBox.Show("Already process for this month", CompanyName);
                            CmbMonth.SelectedIndex = -1;
                            CmbMonth.Focus();
                            return;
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

        private void TxtYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtYear.Text != "")
                {
                    if (TxtYear.Text.Length == 4)
                    {
                        //if (StrAction == "Save")
                        //{
                        //    if (SW.ChkRepeatDataThree("Tbl_SalaryProcess", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text,"Category",CmbCategory.Text) == false)
                        //    {
                        //        MessageBox.Show("Already process for this month", CompanyName);
                        //        TxtYear.Clear();
                        //        TxtYear.Focus();
                        //        return;
                        //    }
                        //}
                    }
                    else
                    {
                        MessageBox.Show("Enter Valid Year", CompanyName);
                        TxtYear.Clear();
                        TxtYear.Focus();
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

        private void TxtYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    e.Handled = true;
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

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    SW.NumbersOnly(TxtYear.Text, e);
                }
                else
                {
                    e.Handled = true;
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

        private void TbCtrlSalaryProcess_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlSalaryProcess.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    CmbMonth.SelectedIndex = -1;
                    CmbSMonth.SelectedIndex = -1;
              
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        CmbMonth.Enabled = true;
                        CmbSalaryMonth.Enabled = true;
                        CmbCategory.Enabled = true;
                        ShowCurrentMonthYear();
                        ShowSalaryMonthYear();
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

        private void TxtSYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtSYear.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbSMonth_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbSMonth.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    String StrSql = "";
                    if (TxtSYear.Text == "")
                    {
                        //StrSql = "Select Distinct Category,PMonth,PYear From Tbl_SalaryProcess Where PMonth='" + CmbSMonth.Text + "'";
                        dt = BL.SelectSalaryProcess("", "","", CmbSMonth.Text, "","TextChanged1");
                    }
                    else
                    {
                        //StrSql = "Select Distinct Category,PMonth,PYear From Tbl_SalaryProcess Where PMonth='" + CmbSMonth.Text + "' and PYear='" + TxtSYear.Text + "'";
                        dt = BL.SelectSalaryProcess("", "","", CmbSMonth.Text, TxtSYear.Text,"TextChanged2");
                    }
                    cmd = new SqlCommand(StrSql, con);
                    GrdSSalaryProcess.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSSalaryProcess.Rows.Add();
                            GrdSSalaryProcess.Rows[i].Cells[0].Value = dt.Rows[i]["Category"].ToString();
                            GrdSSalaryProcess.Rows[i].Cells[1].Value = dt.Rows[i]["PMonth"].ToString();
                            GrdSSalaryProcess.Rows[i].Cells[2].Value = dt.Rows[i]["PYear"].ToString();
                            GrdSSalaryProcess.Rows[i].Cells[3].Value = dt.Rows[i]["SalaryMon"].ToString();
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

        private void TxtSYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSYear.Text != "")
                {
                    if (TxtSYear.Text.Length == 4)
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        String StrSql = "";
                        if (CmbSMonth.Text == "")
                        {
                            //StrSql = "Select Distinct Category,PMonth,PYear From Tbl_SalaryProcess Where PYear='" + TxtSYear.Text + "'";
                            dt = BL.SelectSalaryProcess("", "", "","", TxtSYear.Text,"Validated1");
                        }
                        else
                        {
                            //StrSql = "Select Distinct Category,PMonth,PYear From Tbl_SalaryProcess Where PYear='" + TxtSYear.Text + "' and PMonth='" + CmbSMonth.Text + "'";
                            dt = BL.SelectSalaryProcess("", "", "", CmbSMonth.Text, TxtSYear.Text,"Validated2");
                        }
                        cmd = new SqlCommand(StrSql, con);
                        GrdSSalaryProcess.Rows.Clear();
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdSSalaryProcess.Rows.Add();
                                GrdSSalaryProcess.Rows[i].Cells[0].Value = dt.Rows[i]["Category"].ToString();
                                GrdSSalaryProcess.Rows[i].Cells[1].Value = dt.Rows[i]["PMonth"].ToString();
                                GrdSSalaryProcess.Rows[i].Cells[2].Value = dt.Rows[i]["PYear"].ToString();
                                GrdSSalaryProcess.Rows[i].Cells[3].Value = dt.Rows[i]["SalaryMon"].ToString();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                CmbSMonth.SelectedIndex = -1;
                TxtSYear.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSSalaryProcess.Rows.Clear();
            dt = BL.SelectArrearSalary("", "", "", "", "", "Fill");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSSalaryProcess.Rows.Add();
                    GrdSSalaryProcess.Rows[i].Cells[0].Value = dt.Rows[i]["Category"].ToString();
                    GrdSSalaryProcess.Rows[i].Cells[1].Value = dt.Rows[i]["PMonth"].ToString();
                    GrdSSalaryProcess.Rows[i].Cells[2].Value = dt.Rows[i]["PYear"].ToString();
                    GrdSSalaryProcess.Rows[i].Cells[3].Value = dt.Rows[i]["SalaryMon"].ToString();
                }
            }
        }

        private void GrdSSalaryProcess_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSSalaryProcess.CurrentCell.ColumnIndex == 4)
                    {
                      
                        SW.SetFunctionalrights("HR", "Arrear Details");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        CmbCategory.Text = Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[0].Value);
                        CmbMonth.Text = Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[1].Value);
                        TxtYear.Text = Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[2].Value);
                        CmbSalaryMonth.Text = Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[3].Value);
                        ShowSalaryMonthYear();
                        DisplayDtTable(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "Select");
                        TbCtrlSalaryProcess.SelectedTab = Add;
                      
                        SW.SWFormButtonStatus(this, "Update");
                        CmbMonth.Enabled = false;
                        CmbCategory.Enabled = false;
                        CmbSalaryMonth.Enabled = false;
                    }
                    else if (GrdSSalaryProcess.CurrentCell.ColumnIndex == 5)
                    {
                       
                        SW.SetFunctionalrights("HR", "Arrear Details");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        //if (SW.ChkReverseDataThree("This Salary Process", "Tbl_SalaryProcessApproval", "PMonth", Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[1].Value), "PYear", Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[2].Value), "Category", Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[0].Value), "Approval") == false)
                        //{
                        //    return;
                        //}
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            System.Data.DataTable DeleteDtData = new System.Data.DataTable();
                            DeleteDtData = BL.SelectArrearSalary(Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[0].Value), Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[1].Value), Convert.ToString(GrdSSalaryProcess.CurrentRow.Cells[2].Value), "", "", "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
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

        private void GrdSSalaryProcess_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSSalaryProcess);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSSalaryProcess_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSSalaryProcess);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String Category, String Month, String Year, String Type)
        {
           
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {

          
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

              
                int MonthNo = CmbMonth.SelectedIndex + 1;
                string Year = Convert.ToString(TxtYear.Text);
                System.Data.DataTable DtDataSelect = new System.Data.DataTable();
               

                DtDataSelect = BL.SelectArrearSalary(CmbCategory.Text,CmbMonth.Text, Year, "", "", "Process");
             
                      
        }

      

    

        private void CmbCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                //if (CmbCategory.Text != "")
                //{
                //    if (StrAction == "Save")
                //    {
                //        GrdSalaryProcess.Rows.Clear();
                //        if (SW.ChkRepeatDataThree("Tbl_SalaryProcess", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text, "Category", CmbCategory.Text) == false)
                //        {
                //            MessageBox.Show("Already process for this month", CompanyName);
                //            CmbCategory.SelectedIndex = -1;
                //            CmbCategory.Focus();
                //            return;
                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

    

      

        private void GrdSalaryProcess_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbCategory_Enter(object sender, EventArgs e)
        {
            CmbCategory.Items.Clear();
            dt = BL.ArrearSalaryLocation("", "Selectlocation");
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                CmbCategory.Items.Add(dt.Rows[i]["LocationCode"].ToString());
            }
        }

     
    }
}