using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmLeaveEnhancement : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IncNo;

        DataTable dt = new DataTable();

        public FrmLeaveEnhancement()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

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

        public void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_LeaveEnhancement", "IncNo","", "", MdlAuto.StrAccYear, "");
            TxtTransNo.Text = Convert.ToString(String.Format("{0:D4}", IncNo));
            //TxtLeaEnAmt.Text = MdlAuto.StrAccYear;
            TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //TxtEffDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }
        public void Digit()
        {
            TxtLeaEnAmt.Text = "0.00";
            TxtLeaBal.Text = "0.00";
            //TxtNoOfLeave.Text = "0";
        }

        private void FrmDesignation_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdEmpLocMap);
                SW.SWRowHeaderNo(GrdEmpLocMap);
                SW.SetFunctionalrights("HR", "Leave Enhancement");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
                Digit();
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDesignation_KeyPress(object sender, KeyPressEventArgs e)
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
                //SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDesignation_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Leave Enhancement");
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Employee":
                  //  SW.SWComSearch("select distinct a.EmployeeCode,b.EmployeeName,b.DepartmentCode,c.DepartmentName,b.DateOfJoin from CurrentLeaveBalance a,Tbl_employeeMaster b,Tbl_DepartmentMaster c where a.EmployeeCode=b.EmployeeCode  and b.DepartmentCode=c.DepartmentCode", "Employee", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "b.DepartmentCode", "Department Code", "c.DepartmentName", "Department Name", "b.DateOfJoin", "Date Of Joining", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct b.SwapCardNo,b.EmployeeName,b.DepartmentCode,c.DepartmentName,b.DateOfJoin from CurrentLeaveBalance a,Tbl_employeeMaster b,Tbl_DepartmentMaster c where a.EmployeeCode=b.EmployeeCode  and b.DepartmentCode=c.DepartmentCode", "Employee", "b.SwapCardNo", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "b.DepartmentCode", "Department Code", "c.DepartmentName", "Department Name", "b.DateOfJoin", "Date Of Joining", "", "", "", "", "", 0, "");
                
                  break;
                //case "Location":
                //    SW.SWComSearch("select * from(select distinct BussinessDivCode,BussinessDivName from Tbl_BussinessDivision except select distinct BussinessDivCode,BussinessDivName from Tbl_BussinessDivision where BussinessDivName='" + TxtLeaBal.Text+ "')a", "Location", "BussinessDivCode", "BussinessDivName", this, "", "Bussiness Division Code", "Bussiness Division Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
                case "EmpMap":
                    SW.SWComSearch("select distinct a.TransNo,a.EmpCode,b.EmployeeName,a.Department,a.DateOfJoining from Tbl_LeaveEnhancement a,Tbl_EmployeeMaster b where a.EmpCode=b.EmployeeCode", "EmpMap", " a.TransNo", "a.EmpCode", this, "where", "Trans No", "Employee Code", "Asc", "b.EmployeeName", "Employee Name", "a.Department", "Department", "a.DateOfJoining", "Date Of Joining", "", "", "", "", "", 0, "");
                    break;
            }
        }
       


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Employee":
                    TxtEmpCode.Text = FrmView.listvar;
                    TxtEmpName.Text = FrmView.ListSubVar;
                    TxtDepart.Text = FrmView.ListSubVar1;
                    TxtDepartName.Text = FrmView.ListSubVar2;
                    TxtEffDate.Text =Convert.ToDateTime(FrmView.ListSubVar3).ToString("dd/MM/yyyy");       
            
                       ////DataTable DT = new DataTable();
                       ////DT = BL.SelectLeaveBalance(SW.SWDateNow().ToString("yyyy"), "LeaveCalNow", "", "");

                       //if (TxtEmpCode.Text != "")
                       //{
                       //    DataTable DT = new DataTable();
                       //    DT = BL.SelectLeaveBalance(SW.SWDateNow().ToString("yyyy"), "LeaveCalNow", "", "");
                       //    if (DT.Rows.Count > 0)
                       //    {
                       //        CmbLeaveType.Items.Clear();
                       //        for (int i = 0; i < DT.Rows.Count; i++)
                       //        {
                       //            CmbLeaveType.Items.Add(DT.Rows[i]["LeaveType"].ToString());
                       //            //FillGrid2();
                         
                       //        }
                       //        TxtNoOfLeave.Text = DT.Rows[0]["CurrentMonth"].ToString();
                       //        TxtLeaBal.Text = DT.Rows[0]["BalanceLeave"].ToString();
                       //    }
                          
                       //}
                       //else
                       //{
                       //    MessageBox.Show("Employee Code Should not be Empty", SW.strCompanyName);
                       //}  


                    /////////////////
                     if (TxtEmpCode.Text != "")
                       {
                           DataTable DTall = BL.SelectLeaveBalance( SW.SWDateNow().ToString("yyyy"), "LeaveCalNow","","" );
                           // filter:
                           var filteredRows = DTall.AsEnumerable()
                               .Where(r => r.Field<string>("SwapCardNo") == TxtEmpCode.Text);
                           if (filteredRows.Any())
                           {
                               DataTable DT = filteredRows.CopyToDataTable();

                               CmbLeaveType.Items.Clear();
                               foreach (DataRow row in DT.Rows)
                               {
                                   CmbLeaveType.Items.Add(row["LeaveType"].ToString());

                               }
                               //TxtNoOfLeave.Text = DT.Rows[0]["CurrentMonth"].ToString();
                               //TxtLeaBal.Text = DT.Rows[0]["BalanceLeave"].ToString();
                           }
                           else
                           {
                               // no leave types found for that employee
                               CmbLeaveType.Items.Clear();
                               MessageBox.Show("No leave type data for this employee", SW.strCompanyName);
                           }
                       }
                       else
                       {
                           MessageBox.Show("Employee Code Should not be Empty", SW.strCompanyName);
                       }




                 
                    break;

                case "EmpMap":
                    TxtSLocation.Text = FrmView.ListSubVar;

                    break;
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
            //string a = SW.SWGet_Name("BussinessDivCode", "Tbl_BussinessDivision", "BussinessDivName", TxtCurLoc.Text);
            dt = BL.LeaveEnhancement(TxtTransNo.Text, TxtTransDate.Text, TxtTransNo.Text, MdlAuto.StrAccYear, TxtEmpCode.Text, TxtDepart.Text, TxtLeaBal.Text, TxtNoOfLeave.Text, TxtLeaEnAmt.Text, TxtEffDate.Text, CmbLeaveType.Text, SWOT_MFG.MdlAuto.StrUserName,
                Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Leave Enhancement");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //TxtEmpCode.Focus();
                CmbLeaveType.SelectedIndex = -1;               
                FillGrid();
                CodeGen();
                Digit();
                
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
                }
                //if (Convert.ToDouble(TxtLeaBal.Text) <= Convert.ToDouble(TxtNoOfLeave.Text))
                if (Convert.ToDouble(TxtNoOfLeave.Text) > Convert.ToDouble(TxtLeaBal.Text))
                {
                    MessageBox.Show("No Of Leave Should be Less than Leave Balance", SW.strCompanyName);
                    TxtNoOfLeave.Clear();
                    return;

                }
                //if (TxtEmpCode.Text != "")
                //{
                //    MessageBox.Show("Employee Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtEmpCode.Focus();
                //}
                else
                {
                    if (TxtNoOfLeave.Text == "0")
                    {
                        MessageBox.Show("Please mention No of Leave for this employee");
                        return;
                    }
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Leave Enhancement");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    Digit();
                    TxtEmpCode.Focus();
               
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

        private void TxtDesignationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                    {
                        e.Handled = false;
                    }
                    else
                    {
                        e.Handled = true;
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
                TxtSLocation.Clear();
                //GrdEmpLocMap.Rows.Clear();
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        

        public void DisplayHeaderTable(String TransNo, String FlagType)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectLeaveEnhancement(TransNo, "Select","");
            if (dt.Rows.Count > 0)
            {
                TxtTransNo.Text = dt.Rows[0]["TransNo"].ToString();
                TxtTransDate.Text = Convert.ToDateTime(dt.Rows[0]["TransDate"]).ToString("dd/MM/yyyy");
                TxtEmpCode.Text = dt.Rows[0]["EmpCode"].ToString();
                TxtEmpName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "SwapCardNo", dt.Rows[0]["EmpCode"].ToString());
                TxtDepart.Text = dt.Rows[0]["Department"].ToString();
                TxtDepartName.Text=SW.SWGet_Name("DepartmentName","Tbl_DepartmentMaster","DepartmentCode", dt.Rows[0]["Department"].ToString());
                TxtLeaBal.Text = dt.Rows[0]["LeaveBalance"].ToString();
                TxtLeaEnAmt.Text = dt.Rows[0]["LeaveEnhAmt"].ToString();
               // CmbLeaveType.Text = dt.Rows[0]["LeaveType"].ToString();
                

                CmbLeaveType.Items.Clear();
                foreach (DataRow row in dt.Rows)
                {
                    CmbLeaveType.Items.Add(row["LeaveType"].ToString());

                }
              

                TxtEffDate.Text = Convert.ToDateTime(dt.Rows[0]["DateOfJoining"]).ToString("dd/MM/yyyy");
                TxtNoOfLeave.Text = dt.Rows[0]["NoOfLeave"].ToString();
                
            }
        }
      
     
        private void GrdDesignation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEmpLocMap);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDesignation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEmpLocMap);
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
            GrdEmpLocMap.Rows.Clear();
            DataTable dtf = new DataTable();
            dtf = BL.SelectLeaveEnhancement("", "Fill","");
            if (dtf.Rows.Count > 0)
            {
                //GrdEmpLocMap.AutoGenerateColumns = false;
                //GrdEmpLocMap.DataSource = dtf;
                //SW.SWRowHeaderNo(GrdEmpLocMap);

                for (int i = 0; i < dtf.Rows.Count; i++)
                {
                    GrdEmpLocMap.Rows.Add();
                    GrdEmpLocMap.Rows[i].Cells[0].Value = dtf.Rows[i]["TransNo"].ToString();
                    GrdEmpLocMap.Rows[i].Cells[1].Value = dtf.Rows[i]["EmpCode"].ToString();
                    GrdEmpLocMap.Rows[i].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "SwapCardNo", dtf.Rows[i]["EmpCode"].ToString());
                    GrdEmpLocMap.Rows[i].Cells[3].Value = dtf.Rows[i]["Department"].ToString();
                    GrdEmpLocMap.Rows[i].Cells[4].Value = Convert.ToDateTime(dtf.Rows[i]["DateOfJoining"]).ToString("dd/MM/yyyy");
                }
            }
        }


        private void FillGrid1()
        {
            //GrdEmpLocMap.Rows.Clear();
            DataTable dtf = new DataTable();
            dtf = BL.SelectLeaveEnhancement("", "ShowAll", "");
            if (dtf.Rows.Count > 0)
            {
                GrdEmpLocMap.AutoGenerateColumns = false;
                GrdEmpLocMap.DataSource = dtf;
                SW.SWRowHeaderNo(GrdEmpLocMap);

            }
        }
      
        
        private void FrmDesignation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Designation", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Designation", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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

       

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTransDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtEntDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtTransDate);
                    }
                    else
                    {
                        e.Handled = false;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEffDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtEffDate);
                    }
                    else
                    {
                        e.Handled = false;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveEnhancement");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveEnhancement");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveEnhancement");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTranLoc_DoubleClick(object sender, EventArgs e)
        {
          
        }

        private void TxtTranLoc_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtTranLoc_Leave(object sender, EventArgs e)
        {
          
        }

        private void TxtTranLoc_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtTranLoc_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void GrdEmpLocMap_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
           
                if (Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdEmpLocMap.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("HR", "Leave Enhancement");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtTransNo.Text = Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[0].Value);
                        TxtEmpCode.Text = Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[1].Value);
                        TxtEmpName.Text = Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[2].Value);
                        TxtDepart.Text = Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[3].Value);
                        TxtEffDate.Text = Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[4].Value);
                        DisplayHeaderTable(Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[0].Value), "Select");
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdEmpLocMap.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("HR", "Leave Enhancement");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectLeaveEnhancement(Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[0].Value), "Delete","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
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

        private void TxtSLocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EmpMap");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveEnhancement");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EmpMap");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveEnhancement");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EmpMap");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveEnhancement");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocation.Text != "")
                {
                    //GrdEmpLocMap.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectLeaveEnhancement(FrmView.listvar, "Select1","");
                    if (dt.Rows.Count > 0)
                    {

                        GrdEmpLocMap.AutoGenerateColumns = false;
                        GrdEmpLocMap.DataSource = dt;
                        SW.SWRowHeaderNo(GrdEmpLocMap);
                        //for (int i = 0; i < dt.Rows.Count; i++)
                        //{
                        //    GrdEmpLocMap.Rows.Add();
                        //    GrdEmpLocMap.Rows[i].Cells[0].Value = dt.Rows[i]["TransNo"].ToString();
                        //    GrdEmpLocMap.Rows[i].Cells[1].Value = dt.Rows[i]["EmpCode"].ToString();
                        //    GrdEmpLocMap.Rows[i].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmpCode"].ToString());
                        //    GrdEmpLocMap.Rows[i].Cells[3].Value = dt.Rows[i]["Department"].ToString();
                        //    GrdEmpLocMap.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["DateOfJoining"]).ToString("dd/MM/yyyy");
                        //}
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

        private void TxtTranLocCode_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtEmpCode_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtTranLoc_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLeaBal_TextChanged(object sender, EventArgs e)
        {

        }

        private void CmbLeaveType_Enter(object sender, EventArgs e)
        {
            //if (TxtEmpCode.Text != "")
            //{
            //    DataTable DT = BL.SelectLeaveEnhancement(TxtTransNo.Text, "LeaveType", "");

            //    if (DT.Rows.Count > 0)
            //    {
            //        CmbLeaveType.Items.Clear();
            //        for (int i = 0; i < DT.Rows.Count; i++)
            //        {
            //            CmbLeaveType.Items.Add(DT.Rows[i]["ShortName"].ToString());
            //            //FillGrid2();

            //        }
            //    }
            //}
            //else
            //{
            //    MessageBox.Show("Employee Code Should not be Empty", SW.strCompanyName);
            //}  

            
        }

        private void TxtLeaBal_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtLeaBal.Text, e);
        }

        private void TxtNoOfLeave_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtNoOfLeave.Text, e);
        }

        private void TxtLeaEnAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtLeaEnAmt.Text, e);
        }

        private void CmbLeaveType_SelectedIndexChanged(object sender, EventArgs e)
        {
          /*  if (TxtEmpCode.Text != "")
            {
                //double NoOfL=0.00;
                //double NoOfL1 = 0.00;
                //double NoOfL2 = 0.00;
                //string NoOfLeave = SW.SWGet_SumQtyTwo("NoOfLeave", "Tbl_LeaveEnhancement", "EmpCode", TxtEmpCode.Text, "LeaveType", CmbLeaveType.Text);
                //string NoOfLeave1 = SW.SWGet_NameTwo("LeaveDays", "CurrentLeaveBalance", "EmployeeCode", TxtEmpCode.Text, "LeaveType", CmbLeaveType.Text);
                
                //NoOfL = Convert.ToDouble(NoOfLeave);
                //NoOfL1 = Convert.ToDouble(NoOfLeave1);
                //NoOfL2 =  NoOfL1 - NoOfL;
                //TxtLeaBal.Text = Convert.ToString(NoOfL2);
                //DataTable DT = new DataTable();
                //DT = BL.SelectLeaveBalance(SW.SWDateNow().ToString("yyyy"), "LeaveCalNow", "", "");

                TxtLeaBal.Text = SW.SWGet_NameTwo("LeaveDays", "CurrentLeaveBalance", "EmployeeCode", TxtEmpCode.Text, "LeaveType", CmbLeaveType.Text);
            }
            else
            {
               // MessageBox.Show("Employee Code Should not be Empty", SW.strCompanyName);
            }*/
///////////////////////////////////

            if (TxtEmpCode.Text != "")
            {
                DataTable DTall = BL.SelectLeaveBalance(SW.SWDateNow().ToString("yyyy"),"LeaveCalNow", "", "" );
                // filter
                var filteredRows = DTall.AsEnumerable()
                    .Where(r => r.Field<string>("SwapCardNo") == TxtEmpCode.Text);
                if (filteredRows.Any())
                {
                    DataTable DT = filteredRows.CopyToDataTable();

                    //CmbLeaveType.Items.Clear();
                    //foreach (DataRow row in DT.Rows)
                    //{
                    //    CmbLeaveType.Items.Add(row["LeaveType"].ToString());
                    //}

                    // **Set the default leave type value** here, e.g. "CL"
                   // string defaultLeaveType = "CL";   // or "EL", or get from somewhere
                    string defaultLeaveType = CmbLeaveType.Text;
                    if (CmbLeaveType.Items.Contains(defaultLeaveType))
                    {
                        CmbLeaveType.SelectedItem = defaultLeaveType;
                    }
                    else
                    {
                        // Optionally pick the first one
                        CmbLeaveType.SelectedIndex = 0;
                    }

                    // Now find the row in DT matching the selected leave type
                    DataRow defaultRow = DT.AsEnumerable()
                        .FirstOrDefault(r => r.Field<string>("LeaveType")
                                             == CmbLeaveType.SelectedItem.ToString());

                    if (defaultRow != null)
                    {
                        TxtNoOfLeave.Text = defaultRow["CurrentMonth"].ToString();
                        TxtLeaBal.Text = defaultRow["BalanceLeave"].ToString();
                    }
                    else
                    {
                        // fallback if somehow it doesn't match
                        TxtNoOfLeave.Text = DT.Rows[0]["CurrentMonth"].ToString();
                        TxtLeaBal.Text = DT.Rows[0]["BalanceLeave"].ToString();
                    }
                }
                else
                {
                    CmbLeaveType.Items.Clear();
                    MessageBox.Show("No leave type data for this employee", SW.strCompanyName);
                }
            }
            else
            {
                MessageBox.Show("Employee Code Should not be Empty", SW.strCompanyName);
            }





        }

        private void TxtNoOfLeave_Validated(object sender, EventArgs e)
        {
            //Double LeaveBalance = 0.00, NoofLeave = 0.00;
            //LeaveBalance = Convert.ToDouble(TxtLeaBal.Text.ToString());
            //NoofLeave = Convert.ToDouble(TxtNoOfLeave.Text.ToString());
            //if (LeaveBalance <= NoofLeave)       
            //{
            //    MessageBox.Show("No Of Leave Should be Less than Leave Balance", SW.strCompanyName);
            //    TxtNoOfLeave.Clear();
            //    return;

            //}
            
        }

        private void TxtDepart_TextChanged(object sender, EventArgs e)
        {
            //DataTable DT = new DataTable();
            //DT = BL.SelectLeaveBalance(SW.SWDateNow().ToString("yyyy"), "LeaveCalNow", "", "");
        }
    }
}
