using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmLoginEmployee : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrTmpInc;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmLoginEmployee()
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

        private void FrmEmployee_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
               
                StrAction = "Update";
                SW.SWFormButtonStatus(this, "Update");
                CmbWorkingStatus.Text = "Active";
                TxtEmployeeName.Focus();
                employeename();
                //TabPage page2 = TbCtrlEmployee.TabPages[1];
                //page2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }




        private void FrmEmployee_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmEmployee_FormClosing(object sender, FormClosingEventArgs e)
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

        public void employeename()
        {
            DataTable dtdataselect = new DataTable();
            int revision = 0;
            string Employeecode=SW.SWGet_Name("EmployeeCode","Tbl_LoginDetails","UserName",MdlAuto.StrUserName);

            dtdataselect = BL.LoginEmployee("Revision",Employeecode);
            for (int i = 0; i < dtdataselect.Rows.Count; i++)
            {
                if (dtdataselect.Rows[i]["revisionno"].ToString() == "")
                {
                    revision = 0;
                }
                else
                {
                    revision = Convert.ToInt32(dtdataselect.Rows[i]["revisionno"].ToString());
                }
               
                
            }
            if(dtdataselect.Columns.Count >0)
            {
                dtdataselect.Columns.Clear();
            }

            DisplayHeaderTable(Employeecode, Convert.ToString(revision), "SelectRevision");
            
           
        }

        public void Callsearch(string _strOpt)
        {
            String StrSql, Where = "Where";
            switch (_strOpt)
            {
                case "EmployeeMaster":
                        StrSql = "Select Distinct EmployeeCode,EmployeeName From Tbl_EmployeeMasterRev";
                        Where = "";
                    SW.SWComSearch(StrSql, "EmployeeMaster", "EmployeeCode", "EmployeeName", this, "" + Where + "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "DepartmentMaster":
                    if (TbCtrlEmployee.SelectedTab.Text == "Add")
                    {
                        SW.SWComSearch("select distinct DepartmentCode,DepartmentName from Tbl_DepartmentMaster", "DepartmentMaster", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        StrSql = "Select Distinct A.DepartmentCode,B.DepartmentName From Tbl_EmployeeMasterRev A,Tbl_DepartmentMaster B Where A.DepartmentCode=B.DepartmentCode";
                        SW.SWComSearch(StrSql, "DepartmentMaster", "A.DepartmentCode", "B.DepartmentName", this, "" + Where + "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
                case "DesignationMaster":
                    if (TbCtrlEmployee.SelectedTab.Text == "Add")
                    {
                        SW.SWComSearch("select distinct DesignationCode,DesignationName from Tbl_DesignationMaster Where DepartmentCode='" + TxtDepartmentCode.Text + "'", "DesignationMaster", "DesignationCode", "DesignationName", this, "Where", "Designation Code", "Designation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {                 
                        StrSql = "Select Distinct A.DesignationCode,B.DesignationName From Tbl_EmployeeMasterRev A,Tbl_DesignationMaster B Where A.DesignationCode=B.DesignationCode";
                        SW.SWComSearch(StrSql, "DesignationMaster", "A.DesignationCode", "B.DesignationName", this, "" + Where + "", "Designation Code", "Designation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "EmployeeMaster":
                  
                    break;
                case "DepartmentMaster":
                    if (TbCtrlEmployee.SelectedTab.Text == "Add")
                    {

                    }
                   
                    break;
                case "DesignationMaster":
                    if (TbCtrlEmployee.SelectedTab.Text == "Add")
                    {
                        TxtDesignationCode.Text = FrmView.listvar;
                        TxtDesignationName.Text = FrmView.ListSubVar;
                        TxtDepartmentCode.Focus();
                    }
                  
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
           
            if (StrAction == "Update")
            {
                int intMaxRevNo = SW.SWGetMaxValue("Tbl_EmployeeMasterRev", "RevisionNo", "", "EmployeeCode", TxtEmployeeCode.Text, "");
                if (ChkRevision.Checked==true)
                {
                    StrFlagtype = "Update";
                    InsertEmployee(StrFlagtype);
                }
                else if (intMaxRevNo == Convert.ToInt16(TxtRevisionNo.Text))
                {
                    StrFlagtype = "Update";
                    InsertEmployee(StrFlagtype);
                }
                else
                {
                    MessageBox.Show("Update only final revised Employee", SW.strCompanyName);
                }
            }
        }

        private void InsertEmployee(String Type)
        {
            //DataTable dt = new DataTable();

            //String Gender = "";
            //int DailyTimeSheet = 0;
            //int Present = 0;
            //if (ChkDailyTimeSheet.Checked == true)
            //{
            //    DailyTimeSheet = 1;
            //}
            //if (ChkPresent.Checked == true)
            //{
            //    Present = 1;
            //}
            //if (RdoBtnMale.Checked == true)
            //{
            //    Gender = "Male";
            //}
            //else if (RdoBtnFemale.Checked == true)
            //{
            //    Gender = "FeMale";
            //}
            //String StrImagePath = "";
            //if (PictureBox.ImageLocation != null && PictureBox.ImageLocation !="")
            //{
            //    StrImagePath = PictureBox.ImageLocation.ToString();
            //    FileInfo VarFile = new FileInfo(StrImagePath);
            //    String StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Photos\\";
            //    String StrFileName = TxtEmployeeCode.Text + DateTime.Now.ToString("ddMMyyyyhhmmss") + ".jpg";
            //    VarFile.CopyTo(StrFolderPath + StrFileName);
            //    StrImagePath = StrFolderPath + StrFileName;
            //}
            //string StrRevionFlag = "";
            //if (ChkRevision.Checked == true)
            //{
            //    StrRevionFlag = "1";
            //}
            //else
            //{
            //    StrRevionFlag = "0";
            //}
     

            //dt = BL.EmployeeMaster(TxtEmployeeCode.Text, TxtEmployeeName.Text, StrTmpInc, TxtDesignationCode.Text, TxtDepartmentCode.Text,
            //    TxtDateOfJoin.Text, TxtDateOfConfirm.Text, CmbWorkingStatus.Text, TxtDateOfResign.Text, TxtQualification1.Text,TxtYearOfPassing1.Text,
            //    TxtQualification2.Text,TxtYearOfPassing2.Text, Gender.ToString(), TxtDateOfBirth.Text, CmbMaritalStatus.Text,TxtPFNo.Text,
            //    TxtIDCardNo.Text,TxtSwapCardNo.Text,TxtSalaryACNo.Text,StrImagePath.ToString(), TxtTempAddress1.Text, TxtTempAddress2.Text, TxtTempCity.Text,
            //    TxtTempPincode.Text, TxtTempState.Text, TxtTempCountry.Text, TxtTempPhoneNo.Text, TxtPermtAddress1.Text, TxtPermtAddress2.Text,
            //    TxtPermtCity.Text, TxtPermtPincode.Text, TxtPermtState.Text, TxtPermtCounty.Text, TxtPermtPhoneNo.Text, TxtMobileNo1.Text,
            //    TxtEmail1.Text,TxtMobileNo2.Text,TxtEmail2.Text,TxtPreviousExperiencedYears.Text,TxtPreviousExperiencedMonths.Text,
            //    TxtCurrentExperiencedYears.Text,TxtCurrentExperiencedMonths.Text,TxtExperiencedYears.Text,TxtExperiencedMonths.Text, 
            //    StrRevionFlag.ToString(), TxtRevisionNo.Text, TxtDateOfRevision.Text, SWOT_MFG.MdlAuto.StrUserName,
            //    (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,CmbCategory.Text,DailyTimeSheet,Present,TxtBankName.Text,TxtSpouseName.Text);

            //StrErrorResult = BL.checkErrorinDatatable(dt);
            //if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            //{
            //    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //    SW.SWCntrlsClear(this);
            //    StrAction = "Update";
            //    SW.SWFormButtonStatus(this, "Update");
            //    ChkRevision.Visible = false;
            //    TxtRevisionNo.Visible = false;
            //    TxtDateOfRevision.Visible = false;
            //    LblRevisionNo.Visible = false;
            //    LblDateOfRevision.Visible = false;
            //    CmbDepartment.Text = "";
            //    DTP4.Visible = false;
            //    LblS13.Visible = false;
            //    LblS14.Visible = false;
            //    PictureBox.ImageLocation = null;
            //    TxtEmployeeName.Focus();
            //}
            //else
            //{
            //    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            //}
            //employeename();
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Update")
                {
                    StrAction = "Update";
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtEmployeeCode.Text == "")
                {
                    MessageBox.Show("Employee Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEmployeeCode.Focus();
                }
                else
                {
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Update");
                    SW.SWCntrlsClear(this);
                    StrAction = "Update";
                    ChkRevision.Visible = false;
                    TxtRevisionNo.Visible = false;
                    TxtDateOfRevision.Visible = false;
                    LblRevisionNo.Visible = false;
                    LblDateOfRevision.Visible = false;
                    DTP4.Visible = false;
                    LblS13.Visible = false;
                    LblS14.Visible = false;
                    CmbDepartment.Text = "";
                    //AutoEmployeeCode();
                    PictureBox.ImageLocation = null;
                    TxtEmployeeName.Focus();
                    employeename();
                    this.Hide();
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

        private void TxtEmployeeCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtEmployeeCode.Text != "")
                {
                    if (StrAction == "Update")
                    {
                        if (SW.ChkRepeatData("Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text) == false)
                        {
                            TxtEmployeeCode.Text = "";
                            TxtEmployeeCode.Focus();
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

        private void TxtDesignationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    Callsearch("DesignationMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoginEmployeeMaster");
                    FrmV.ShowDialog(this);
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

        private void TxtDesignationName_Enter(object sender, EventArgs e)
        {
            try
            {
                if ( StrAction == "Update")
                {
                    SW.VisibleF1Hlp(LblS4, LblHelp, 0);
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

        private void TxtDesignationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DesignationMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoginEmployeeMaster");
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

        private void TxtDesignationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DesignationMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoginEmployeeMaster");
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

        private void TxtDesignationName_Leave(object sender, EventArgs e)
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

        private void CmbDepartment_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbDepartment.Text != "")
                {
                    TxtDepartmentCode.Text = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", CmbDepartment.Text);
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

        private void CmbDepartment_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrDepartmentName = "";
                con = SW.SwotConnection();
                con.Open();
                CmbDepartment.Items.Clear();
                cmd = new SqlCommand("select distinct DepartmentName from Tbl_DepartmentMaster", con);
                TheReader = cmd.ExecuteReader();
                CmbDepartment.Items.Clear();
                while (TheReader.Read())
                {
                    StrDepartmentName = TheReader["DepartmentName"].ToString();

                    if (StrDepartmentName != "" && StrDepartmentName != null)
                    {
                        CmbDepartment.Items.Add(StrDepartmentName);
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void CmbWorkingStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbWorkingStatus.Text == "Resign")
                {
                    LblDateOfResign.Visible = true;
                    TxtDateOfResign.Visible = true;
                    DTP1.Visible = true;
                    LblS12.Visible = true;
                    DTP1.BringToFront();
                    TxtDateOfResign.Tag = "D Date Of Resign";
                }
                else
                {
                    LblDateOfResign.Visible = false;
                    TxtDateOfResign.Visible = false;
                    DTP1.Visible = false;
                    LblS12.Visible = false;
                    TxtDateOfResign.Tag = "";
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

        private void CmbWorkingStatus_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Down || e.KeyCode == Keys.Up || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                {
                    e.Handled = false;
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

        private void TxtDateOfJoin_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS9, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            
        }

        private void TxtDateOfJoin_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtDateOfJoin);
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

        private void TxtDateOfJoin_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDateOfJoin.Text != "")
                {
                    if (TxtDateOfJoin.Text.Length < 10)
                    {
                        SW.IsDate(TxtDateOfJoin.Text);
                        TxtDateOfJoin.Clear();
                        TxtDateOfJoin.Focus();
                    }
                    else
                    {
                        if (TxtDateOfConfirm.Text != "")
                        {
                            if (SW.EntryDtChkGrt("Date Of Join", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Confirm") == false)
                            {
                                TxtDateOfJoin.Text = "";
                                TxtDateOfJoin.Focus();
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

        private void TxtDateOfJoin_TextChanged(object sender, EventArgs e)
         {
            try
            {
                if (TxtDateOfJoin.Text != "")
                {
                    if (TxtDateOfJoin.Text.Length == 10)
                    {
                        DataTable ExpDtDate = new DataTable();
                        ExpDtDate = BL.EmployeeExperienceCal(TxtDateOfJoin.Text);
                        TxtCurrentExperiencedYears.Text = ExpDtDate.Rows[0][0].ToString();
                        TxtCurrentExperiencedMonths.Text = ExpDtDate.Rows[0][1].ToString();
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDateOfJoin.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDateOfJoin.Text != "")
                {
                    if (TxtDateOfConfirm.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Date Of Join", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Confirm") == false)
                        {
                            TxtDateOfJoin.Text = "";
                            TxtDateOfJoin.Focus();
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

        private void TxtDateOfConfirm_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtDateOfConfirm, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDateOfConfirm_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtDateOfConfirm);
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

        private void TxtDateOfConfirm_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDateOfConfirm.Text != "")
                {
                    if (TxtDateOfConfirm.Text.Length < 10)
                    {
                        SW.IsDate(TxtDateOfConfirm.Text);
                        TxtDateOfConfirm.Clear();
                        TxtDateOfConfirm.Focus();
                    }
                    else
                    {
                        if (TxtDateOfJoin.Text != "")
                        {
                            if (SW.EntryDtChk("Date Of Confirm", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfConfirm.Text), "Date Of Jion") == false)
                            {
                                TxtDateOfConfirm.Text = "";
                                TxtDateOfConfirm.Focus();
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDateOfConfirm.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDateOfJoin.Text != "")
                {
                    if (TxtDateOfConfirm.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Confirm", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfConfirm.Text), "Date Of Jion") == false)
                        {
                            TxtDateOfConfirm.Text = "";
                            TxtDateOfConfirm.Focus();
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

        private void TxtDateOfResign_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS12, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDateOfResign_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtDateOfResign);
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

        private void TxtDateOfResign_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDateOfResign.Text != "")
                {
                    if (TxtDateOfResign.Text.Length < 10)
                    {
                        SW.IsDate(TxtDateOfResign.Text);
                        TxtDateOfResign.Clear();
                        TxtDateOfResign.Focus();
                    }
                    else
                    {
                        if (TxtDateOfJoin.Text != "")
                        {
                            if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfResign.Text), "Date Of Jion") == false)
                            {
                                TxtDateOfResign.Text = "";
                                TxtDateOfResign.Focus();
                            }
                        }
                        if (TxtDateOfConfirm.Text != "")
                        {
                            if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtDateOfResign.Text), "Date Of Confirm") == false)
                            {
                                TxtDateOfResign.Text = "";
                                TxtDateOfResign.Focus();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDateOfResign.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDateOfResign.Text != "")
                {
                    if (TxtDateOfJoin.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfResign.Text), "Date Of Jion") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
                        }
                    }
                    if (TxtDateOfConfirm.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtDateOfResign.Text), "Date Of Confirm") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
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

        private void TxtDateOfRevision_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS14, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDateOfRevision_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtDateOfRevision);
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

        private void TxtDateOfRevision_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDateOfRevision.Text != "")
                {
                    if (TxtDateOfRevision.Text.Length < 10)
                    {
                        SW.IsDate(TxtDateOfRevision.Text);
                        TxtDateOfRevision.Clear();
                        TxtDateOfRevision.Focus();
                    }
                    else
                    {
                        if (TxtDateOfJoin.Text != "")
                        {
                            if (SW.EntryDtChk("Date Of Revision", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfRevision.Text), "Date Of Jion") == false)
                            {
                                TxtDateOfResign.Text = "";
                                TxtDateOfResign.Focus();
                            }
                        }
                        if (TxtDateOfConfirm.Text != "")
                        {
                            if (SW.EntryDtChk("Date Of Revision", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtDateOfRevision.Text), "Date Of Confirm") == false)
                            {
                                TxtDateOfResign.Text = "";
                                TxtDateOfResign.Focus();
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDateOfResign.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDateOfRevision.Text != "")
                {
                    if (TxtDateOfJoin.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Revision", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfRevision.Text), "Date Of Jion") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
                        }
                    }
                    if (TxtDateOfConfirm.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Revision", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtDateOfRevision.Text), "Date Of Confirm") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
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

        private void ChkRevision_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (ChkRevision.Checked == true)
                    {
                        LblRevisionNo.Visible = true;
                        LblDateOfRevision.Visible = true;
                        TxtRevisionNo.Visible = true;
                        TxtDateOfRevision.Visible = true;
                        DTP4.Visible = true;
                        DTP4.BringToFront();
                        LblS14.Visible = true;

                        int count = 0;
                        SqlConnection con;
                        con = SW.SwotConnection();
                        con.Open();
                        SqlCommand cmd = new SqlCommand("Select Max(RevisionNo) as 'RevisionNo' From Tbl_EmployeeMasterRev Where EmployeeCode='" + TxtEmployeeCode.Text + "'", con);
                        SqlDataReader dr;
                        dr = cmd.ExecuteReader();

                        while (dr.Read())
                        {
                            if (dr["RevisionNo"] == DBNull.Value)
                            {
                                count = 1;
                            }
                            else
                            {
                                count = Convert.ToInt32(dr["RevisionNo"].ToString());
                                count += 1;
                            }
                        }
                        TxtRevisionNo.Text = count.ToString();
                        dr.Close();
                        con.Close();
                        TxtDateOfRevision.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    }

                    else
                    {
                        LblRevisionNo.Visible = false;
                        LblDateOfRevision.Visible = false;
                        TxtRevisionNo.Visible = false;
                        TxtDateOfRevision.Visible = false;
                        DTP4.Visible = false;
                        LblS14.Visible = false;
                        TxtRevisionNo.Clear();
                        TxtDateOfRevision.Clear();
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

        private void TxtDateOfBirth_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS6, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDateOfBirth_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtDateOfBirth);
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

        private void TxtDateOfBirth_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDateOfBirth.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTempPincode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtTempPincode.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTempPincode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTempPincode.Text != "")
                {
                    if (TxtTempPincode.Text.Length < 6)
                    {
                        MessageBox.Show("Invalid PinCode", SW.strCompanyName);
                        TxtTempPincode.Focus();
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

        private void TxtTempPhoneNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                String txtValue = "1234567890 ,-/\b";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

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

        private void TxtPermtPincode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtPermtPincode.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPermtPincode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPermtPincode.Text != "")
                {
                    if (TxtPermtPincode.Text.Length < 6)
                    {
                        MessageBox.Show("Invalid PinCode", SW.strCompanyName);
                        TxtPermtPincode.Focus();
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

        private void TxtPermtPhoneNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                String txtValue = "1234567890 ,-/\b";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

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

        private void TxtMobileNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                String txtValue = "1234567890\b";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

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

        private void TxtMobilNo2_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                String txtValue = "1234567890\b";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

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

        private void TxtEmail_Validated(object sender, EventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" +
             @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" +
             @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                if (TxtEmail1.Text.Length > 0)
                {
                    if (_EMail.IsMatch(TxtEmail1.Text))
                    {

                    }
                    else
                    {
                        MessageBox.Show("Invaid E-Mail",SW.strCompanyName);
                        TxtEmail1.Clear();
                        TxtEmail1.Focus();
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

        private void TxtEmail2_Validated(object sender, EventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" +
             @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" +
             @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                if (TxtEmail1.Text.Length > 0)
                {
                    if (_EMail.IsMatch(TxtEmail2.Text))
                    {

                    }
                    else
                    {
                        MessageBox.Show("Invaid E-Mail", SW.strCompanyName);
                        TxtEmail2.Clear();
                        TxtEmail2.Focus();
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

        private void TxtYearOfPassing1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtYearOfPassing1.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtYearOfPassing2_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtYearOfPassing2.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreviousExperiencedYears_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtPreviousExperiencedYears.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreviousExperiencedMonths_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtPreviousExperiencedMonths.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreviousExperiencedMonths_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPreviousExperiencedMonths.Text != "")
                {
                    if (Convert.ToDouble(TxtPreviousExperiencedMonths.Text) > 11)
                    {
                        MessageBox.Show("No of Previous Experienced Months shoud not be greater then 11", SW.strCompanyName);
                        TxtPreviousExperiencedMonths.Text = "";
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

        private void TxtCurrentExperiencedYears_KeyDown(object sender, KeyEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrentExperiencedYears_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void TxtCurrentExperiencedMonths_KeyDown(object sender, KeyEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrentExperiencedMonths_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void TxtExperiencedYears_KeyDown(object sender, KeyEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtExperiencedYears_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void TxtExperiencedMonths_KeyDown(object sender, KeyEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtExperiencedMonths_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void BtnSelectImage_Click(object sender, EventArgs e)
        {
            try
            {
                OpenFileDialog.Title = "Select a File";
                OpenFileDialog.Filter = "Image File|*.jpg||*.gif||*.bmp";
                OpenFileDialog.FileName = "";
                if (OpenFileDialog.ShowDialog() != DialogResult.Cancel)
                {
                    string photo;
                    photo = OpenFileDialog.FileName; ;
                    if (photo != "")
                    {
                        PictureBox.ImageLocation = photo.ToString();
                        PictureBox.SizeMode = PictureBoxSizeMode.StretchImage;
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

        private void BtnClearImage_Click(object sender, EventArgs e)
        {
            try
            {
                PictureBox.ImageLocation = null;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

       
        private void TxtSEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EmployeeMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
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

        private void TxtSDesignationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DesignationMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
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

        private void TxtSDesignationCode_Enter(object sender, EventArgs e)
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

        private void TxtSDesignationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DesignationMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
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

        private void TxtSDesignationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DesignationMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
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

        private void TxtSDesignationCode_Leave(object sender, EventArgs e)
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


     

        private void TxtSDesignationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void TxtSDepartmentCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DepartmentMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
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

        private void TxtSDepartmentCode_Enter(object sender, EventArgs e)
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

        private void TxtSDepartmentCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DepartmentMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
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

        private void TxtSDepartmentCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DepartmentMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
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

        private void TxtSDepartmentCode_Leave(object sender, EventArgs e)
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

        private void TxtSDepartmentName_KeyDown(object sender, KeyEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDepartmentName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void TxtSDepartmentCode_TextChanged(object sender, EventArgs e)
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void TbCtrlEmployee_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlEmployee.SelectedTab.Text == "Edit")
                {             
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWCntrlsClear(this);
                  
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Update";
                        ChkRevision.Visible = false;
                        TxtRevisionNo.Visible = false;
                        TxtDateOfRevision.Visible = false;
                        LblRevisionNo.Visible = false;
                        LblDateOfRevision.Visible = false;
                        DTP4.Visible = false;
                        LblS13.Visible = false;
                        LblS14.Visible = false;
                        //AutoEmployeeCode();
                        TxtEmployeeName.Focus();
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                TheReader.Close();
                con.Close();
               
            }
        }


        public void DisplayHeaderTable(String EmployeeCode, String RevisionNo, String Type)
        {
            String StrDepartmentName = "";
            con = SW.SwotConnection();
            con.Open();
            CmbDepartment.Items.Clear();
            cmd = new SqlCommand("select distinct DepartmentName from Tbl_DepartmentMaster", con);
            TheReader = cmd.ExecuteReader();
            CmbDepartment.Items.Clear();
            while (TheReader.Read())
            {
                StrDepartmentName = TheReader["DepartmentName"].ToString();

                if (StrDepartmentName != "" && StrDepartmentName != null)
                {
                    CmbDepartment.Items.Add(StrDepartmentName);
                }
            }
            TheReader.Close();
            con.Close();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectEmployeeMaster(EmployeeCode, RevisionNo, Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    CmbCategory.Text = SelectDtData.Rows[i]["Category"].ToString();
                    TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    TxtEmployeeName.Text = SelectDtData.Rows[i]["EmployeeName"].ToString();
                    TxtDesignationCode.Text = SelectDtData.Rows[i]["DesignationCode"].ToString();
                    TxtDesignationName.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", SelectDtData.Rows[i]["DesignationCode"].ToString());
                    TxtDepartmentCode.Text = SelectDtData.Rows[i]["DepartmentCode"].ToString();
                    string CODE =TxtDepartmentCode.Text;
                    CmbDepartment.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode",CODE);
                    CmbMaritalStatus.Text = SelectDtData.Rows[i]["MaritalSatus"].ToString();
                    TxtPFNo.Text = SelectDtData.Rows[i]["PFNo"].ToString();
                    TxtIDCardNo.Text = SelectDtData.Rows[i]["IDCardNo"].ToString();
                    TxtSwapCardNo.Text = SelectDtData.Rows[i]["SwapCardNo"].ToString();
                    TxtSalaryACNo.Text = SelectDtData.Rows[i]["SalaryACNo"].ToString();
                    CmbFatherHusband.Text = SelectDtData.Rows[i]["SalaryACNo"].ToString();
                    CmbIDProfType.Text = SelectDtData.Rows[i]["FatherOrHusband"].ToString();
                    TxtIDProfNo.Text = SelectDtData.Rows[i]["IDProfType"].ToString();
                    CmbCategory.Text = SelectDtData.Rows[i]["IDProfNo"].ToString();
                    int DailyTimeSheet;
                    string Daily = SelectDtData.Rows[i]["DailyTimeSheet"].ToString();
                    if (Daily != "" && Daily != null)
                    {
                        DailyTimeSheet = Convert.ToInt32(Daily);
                        if (DailyTimeSheet == 1)
                        {
                            ChkDailyTimeSheet.Checked = true;
                        }
                    }
                    string LATECOUNT = SelectDtData.Rows[i]["latecount"].ToString();
                    if (LATECOUNT == "1")
                    {
                        chklatecount.Checked = true;
                    }
                    int Present;
                    string Presentstr = SelectDtData.Rows[i]["Present"].ToString();
                    if (Daily != "" && Daily != null)
                    {
                        Present = Convert.ToInt32(Presentstr);
                        if (Present == 1)
                        {
                            ChkDailyTimeSheet.Checked = true;
                        }
                    }
                    if (SelectDtData.Rows[i]["DateOfJoin"].ToString() == "")
                    {
                        TxtDateOfJoin.Text = "";
                    }
                    else
                    {
                        TxtDateOfJoin.Text = Convert.ToDateTime(SelectDtData.Rows[i]["DateOfJoin"].ToString()).ToString("dd/MM/yyyy");
                    }
                    if (SelectDtData.Rows[i]["DateOfConfirm"].ToString() == "")
                    {
                        TxtDateOfConfirm.Text = "";
                    }
                    else
                    {
                        TxtDateOfConfirm.Text = Convert.ToDateTime(SelectDtData.Rows[i]["DateOfConfirm"].ToString()).ToString("dd/MM/yyyy");
                    }
                    CmbWorkingStatus.Text = SelectDtData.Rows[i]["WorkingStatus"].ToString();
                    if (SelectDtData.Rows[i]["DateOfResign"].ToString() == "")
                    {
                        TxtDateOfResign.Text = "";
                    }
                    else
                    {
                        TxtDateOfResign.Text = Convert.ToDateTime(SelectDtData.Rows[i]["DateOfResign"].ToString()).ToString("dd/MM/yyyy");
                    }
                    TxtQualification1.Text = SelectDtData.Rows[i]["Qualification1"].ToString();
                    TxtYearOfPassing1.Text = SelectDtData.Rows[i]["YearOfPassing1"].ToString();
                    TxtQualification2.Text = SelectDtData.Rows[i]["Qualification2"].ToString();
                    TxtYearOfPassing2.Text = SelectDtData.Rows[i]["YearOfPassing2"].ToString();
                    if (SelectDtData.Rows[i]["Gender"].ToString() == "Male")
                    {
                        RdoBtnMale.Checked = true;
                    }
                    else if (SelectDtData.Rows[i]["Gender"].ToString() == "Female")
                    {
                        RdoBtnFemale.Checked = true;
                    }
                    if (SelectDtData.Rows[i]["DateOfBirth"].ToString() == "")
                    {
                        TxtDateOfBirth.Text = "";
                    }
                    else
                    {
                        TxtDateOfBirth.Text = Convert.ToDateTime(SelectDtData.Rows[i]["DateOfBirth"].ToString()).ToString("dd/MM/yyyy");
                    }
                    String StrImagePath = "";

                    if (PictureBox.ImageLocation != null)
                    {
                        StrImagePath = PictureBox.ImageLocation.ToString();
                    }
                    PictureBox.ImageLocation = SelectDtData.Rows[i]["ImagePath"].ToString();
                    TxtTempAddress1.Text = SelectDtData.Rows[i]["TempAddress1"].ToString();
                    TxtTempAddress2.Text = SelectDtData.Rows[i]["TempAddress2"].ToString();
                    TxtTempCity.Text = SelectDtData.Rows[i]["TempCity"].ToString();
                    TxtTempPincode.Text = SelectDtData.Rows[i]["TempPincode"].ToString();
                    TxtTempState.Text = SelectDtData.Rows[i]["TempState"].ToString();
                    TxtTempCountry.Text = SelectDtData.Rows[i]["TempCountry"].ToString();
                    TxtTempPhoneNo.Text = SelectDtData.Rows[i]["TempPhoneNo"].ToString();
                    TxtPermtAddress1.Text = SelectDtData.Rows[i]["PermtAddress1"].ToString();
                    TxtPermtAddress2.Text = SelectDtData.Rows[i]["PermtAddress2"].ToString();
                    TxtPermtCity.Text = SelectDtData.Rows[i]["PermtCity"].ToString();
                    TxtPermtPincode.Text = SelectDtData.Rows[i]["PermtPincode"].ToString();
                    TxtPermtState.Text = SelectDtData.Rows[i]["PermtState"].ToString();
                    TxtPermtCounty.Text = SelectDtData.Rows[i]["PermtCountry"].ToString();
                    TxtPermtPhoneNo.Text = SelectDtData.Rows[i]["PermtPhoneNo"].ToString();
                    TxtMobileNo1.Text = SelectDtData.Rows[i]["MobileNo1"].ToString();
                    TxtEmail1.Text = SelectDtData.Rows[i]["Email1"].ToString();
                    TxtMobileNo2.Text = SelectDtData.Rows[i]["MobileNo2"].ToString();
                    TxtEmail2.Text = SelectDtData.Rows[i]["Email2"].ToString();
                    TxtPreviousExperiencedYears.Text = SelectDtData.Rows[i]["PreviousExperiencedYear"].ToString();
                    TxtPreviousExperiencedMonths.Text = SelectDtData.Rows[i]["PreviousExperiencedMonth"].ToString();
                    TxtCurrentExperiencedYears.Text = SelectDtData.Rows[i]["CurrentExperiencedYear"].ToString();
                    TxtCurrentExperiencedMonths.Text = SelectDtData.Rows[i]["CurrentExperiencedMonth"].ToString();
                    TxtExperiencedYears.Text = SelectDtData.Rows[i]["ExperiencedYear"].ToString();
                    TxtExperiencedMonths.Text = SelectDtData.Rows[i]["ExperiencedMonth"].ToString();
                    //if (SelectDtData.Rows[i]["RevisionFlag"].ToString() == "1")
                    //{
                    //    ChkRevision.Checked = true;
                    //}
                    //else
                    //{
                    //    ChkRevision.Checked = false;
                    //}
                    TxtRevisionNo.Text = SelectDtData.Rows[i]["RevisionNo"].ToString();
                    if (SelectDtData.Rows[i]["RevisionDate"].ToString() == "")
                    {
                        TxtDateOfRevision.Text = "";
                    }
                    else
                    {
                        TxtDateOfRevision.Text = Convert.ToDateTime(SelectDtData.Rows[i]["RevisionDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    if (TxtRevisionNo.Text == "0")
                    {
                        TxtDateOfRevision.Text = "";
                    }
                    StrTmpInc = SelectDtData.Rows[i]["IncNo"].ToString();
                    TxtNormalWorkingHours.Text = SelectDtData.Rows[i]["NormalWorkingHours"].ToString();
                    ChkRevision.Visible = true;
                }
            }
        }

    
        private void TxtPreviousExperiencedYears_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateTotalExperience();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreviousExperiencedMonths_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateTotalExperience();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrentExperiencedYears_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateTotalExperience();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrentExperiencedMonths_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateTotalExperience();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CalculateTotalExperience()
        {
            if (TxtPreviousExperiencedYears.Text == "")
                TxtPreviousExperiencedYears.Text = "0";
            if (TxtPreviousExperiencedMonths.Text == "")
                TxtPreviousExperiencedMonths.Text = "0";
            if (TxtCurrentExperiencedYears.Text == "")
                TxtCurrentExperiencedYears.Text = "0";
            if (TxtCurrentExperiencedMonths.Text == "")
                TxtCurrentExperiencedMonths.Text = "0";
            int IntTotalMonths = 0, IntToalYear = 0, IntYearFromMonth = 0; 
            IntTotalMonths = Convert.ToInt16(TxtPreviousExperiencedMonths.Text) + Convert.ToInt16(TxtCurrentExperiencedMonths.Text);
            if (IntTotalMonths > 11)
            {
                IntYearFromMonth = IntTotalMonths / 12;
                IntTotalMonths = IntTotalMonths % 12;
            }
            IntToalYear = Convert.ToInt16(TxtPreviousExperiencedYears.Text) + Convert.ToInt16(TxtCurrentExperiencedYears.Text) + IntYearFromMonth;
            TxtExperiencedYears.Text = IntToalYear.ToString();
            TxtExperiencedMonths.Text = IntTotalMonths.ToString();
        }

        private void FrmLoginEmployee_Activated(object sender, EventArgs e)
        {
            employeename();
        }
    }
}
