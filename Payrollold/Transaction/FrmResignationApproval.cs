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
    public partial class FrmResignationApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;
        DataTable dt = new DataTable();
        
        public FrmResignationApproval()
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
                SqlConnection con = SW.SwotConnection();
                con.Open();
                SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                SqlDataReader TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
            base.WndProc(ref m);
        }

        private void FrmResignationApproval_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SetFunctionalrights("HR", "Resignation Approval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillApproval();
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
                InsertTResignationRequestApproval(StrFlagtype);
            }           
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "ResignationForm":
                    String StrSql = "", Where = "Where";
                    StrSql = "Select Distinct ResignationNo,ResignationDate,a.EmployeeCode,b.EmployeeName From Tbl_ResignationForm  a, Tbl_EmployeeMaster b  Where a.employeecode=b.employeecode and resignationno not in (select ResignationNo from Tbl_ResignationApproval where FinalFlag=1)";
                    SW.SWComSearch(StrSql, "ResignationForm", "ResignationNo", "ResignationDate", this, "" + Where + "", "Resignation No", "Resignation Date", "Desc", "a.EmployeeCode", "Employee Code", "b.EmployeeName", "Employee Name", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "ResignationForm":
                    TxtResignationNo.Text = FrmView.listvar;
                    TxtResignationDate.Text =Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                    TxtEmployeeCode.Text = FrmView.ListSubVar1;
                    TxtEmployeeName.Text =FrmView.ListSubVar2;//SW.SWGet_Name("EmployeeName", "tbl_EmployeeMaster", "EmployeeCode", FrmView.ListSubVar1);
                    DataTable dt = new DataTable();
                    dt = BL.SelectResignation(TxtResignationNo.Text, "Select");
                    if (dt.Rows.Count > 0)
                    {
                        TxtDtOfRel.Text = Convert.ToDateTime(dt.Rows[0]["RelievingDate"]).ToString("dd/MM/yyyy");
                        TxtSubject.Text = dt.Rows[0]["Subject"].ToString();
                        richTxtDescription.Text = dt.Rows[0]["Description"].ToString();
                    }
                    break;
            }
        }

        private void TxtResignationNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ResignationForm");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ResignationApproval");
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

        private void TxtResignationNo_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(LblS6, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtResignationNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ResignationForm");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ResignationApproval");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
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

        private void TxtResignationNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ResignationForm");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ResignationApproval");
                    FrmV.ShowDialog(this);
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

        private void TxtResignationNo_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTResignationRequestApproval(String Type)
        {
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_ResignationApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }
            DataTable dt = new DataTable();
            int FirstLevelFlag = 0;
            int SecondLevelFlag = 0;
            int ThirdLevelFlag = 0;
            String FirstLevelApprovedName = "", SecondLevelApprovedName = "", ThirdLevelApprovedName = "";
            String FirstLevelApprovedDate = "", SecondLevelApprovedDate = "", ThirdLevelApprovedDate = "";
            String FirstLevelApprovalRemarks = "", SecondLevelApprovalRemarks = "", ThirdLevelApprovalRemarks = "";
            String Status = "";
            if (MdlAuto.StrApprovalStage == "1st Level")
            {
                if (CmbStatus.Text == "Approved")
                {
                    FirstLevelFlag = 1;
                    Status = "Approved";
                }
                else if (CmbStatus.Text == "Not-Approved")
                {
                    FirstLevelFlag = 1;
                    Status = "Not Approved";
                }
                SecondLevelFlag = 0;
                ThirdLevelFlag = 0;
                FirstLevelApprovedName = MdlAuto.StrUserName;
                SecondLevelApprovedName = "";
                ThirdLevelApprovedName = "";
                FirstLevelApprovalRemarks = txtRemark1.Text;
                SecondLevelApprovalRemarks = "";
                ThirdLevelApprovalRemarks = "";
                FirstLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                SecondLevelApprovedDate = "";
                ThirdLevelApprovedDate = "";
            }
            else if (MdlAuto.StrApprovalStage == "2nd Level")
            {
                FirstLevelFlag = 1;
                if (CmbStatus.Text == "Approved")
                {
                    SecondLevelFlag = 1;
                    Status = "Approved";
                }
                else if (CmbStatus.Text == "Not-Approved")
                {
                    SecondLevelFlag = 1;
                    Status = "Not Approved";
                }
                ThirdLevelFlag = 0;
                FirstLevelApprovedName = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_ResignationApproval", "ResignationNo", TxtResignationNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedName = MdlAuto.StrUserName;
                ThirdLevelApprovedName = "";
                FirstLevelApprovalRemarks = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_ResignationApproval", "ResignationNo", TxtResignationNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovalRemarks = txtRemark2.Text;
                ThirdLevelApprovalRemarks = "";
                FirstLevelApprovedDate = SW.SWGetTblFld("FirstLevelAppeovedDate", "Tbl_ResignationApproval", "ResignationNo", TxtResignationNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                ThirdLevelApprovedDate = "";
            }
            else if (MdlAuto.StrApprovalStage == "3rd Level")
            {
                FirstLevelFlag = 1;
                SecondLevelFlag = 1;
                if (CmbStatus.Text == "Approved")
                {
                    ThirdLevelFlag = 1;
                    Status = "Approved";
                }
                else if (CmbStatus.Text == "Not-Approved")
                {
                    ThirdLevelFlag = 1;
                    Status = "Not Approved";
                }
                FirstLevelApprovedName = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_ResignationApproval", "ResignationNo", TxtResignationNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedName = SW.SWGetTblFld("SecondLevelApprovedBy", "Tbl_ResignationApproval", "ResignationNo", TxtResignationNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovedName = MdlAuto.StrUserName;
                FirstLevelApprovedDate = SW.SWGetTblFld("FirstLevelAppeovedDate", "Tbl_ResignationApproval", "ResignationNo", TxtResignationNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedDate = SW.SWGetTblFld("SecondLevelApprovedDate", "Tbl_ResignationApproval", "ResignationNo", TxtResignationNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                FirstLevelApprovalRemarks = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_ResignationApproval", "ResignationNo", TxtResignationNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovalRemarks = SW.SWGetTblFld("SecondLevelApprovalRemarks", "Tbl_ResignationApproval", "ResignationNo", TxtResignationNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovalRemarks = "";
            }

            dt = BL.ResignationApproval(TxtEntryNo.Text + '/' + TxtAccountYear1.Text, TxtEntryDate.Text, TxtEntryNo.Text, TxtAccountYear1.Text,
                TxtResignationNo.Text, TxtResignationDate.Text, TxtEmployeeCode.Text, TxtSubject.Text, richTxtDescription.Text, FirstLevelFlag,
                FirstLevelApprovedName, FirstLevelApprovedDate, FirstLevelApprovalRemarks, SecondLevelFlag, SecondLevelApprovedName,
                SecondLevelApprovedDate, SecondLevelApprovalRemarks, ThirdLevelFlag, ThirdLevelApprovedName, ThirdLevelApprovedDate,
                ThirdLevelApprovalRemarks, Status, txtRemark.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"),
                Type,TxtDtOfRel.Text);
            StrErrorResult = BL.checkErrorinDatatable(dt);

            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Resignation Approval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbStatus.SelectedIndex = -1;
                CodeGen();
                this.Close();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FillApproval()
        {
            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            String EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
            if (MdlAuto.StrApprovalStage == "1st Level")
            {
                txtRemark1.Focus();
                txtApproved1.Text = EmployeeName;
                txtApproved1.Visible = true;
                LblApprovedBy1.Visible = true;
                txtRemark1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved2.Visible = false;
                LblApprovedBy2.Visible = false;
                txtRemark2.Visible = false;
                LblRemarksReson2.Visible = false;
                TxtResignationNo.Text = MdlAuto.StrResignationNo;
                TxtResignationDate.Text = Convert.ToDateTime(SW.SWGet_Name("ResignationDate", "Tbl_ResignationForm", "ResignationNo", MdlAuto.StrResignationNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_ResignationForm", "ResignationNo", MdlAuto.StrResignationNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtSubject.Text = SW.SWGet_Name("Subject", "Tbl_ResignationForm", "ResignationNo", MdlAuto.StrResignationNo);
                richTxtDescription.Text = SW.SWGet_Name("Description", "Tbl_ResignationForm", "ResignationNo", MdlAuto.StrResignationNo);
            }
            else if (MdlAuto.StrApprovalStage == "2nd Level")
            {
                txtRemark2.Focus();
                txtApproved2.Text = EmployeeName;
                txtApproved2.Visible = true;
                txtRemark2.Visible = true;
                LblApprovedBy2.Visible = true;
                LblRemarksReson2.Visible = true;
                txtRemark1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved1.Visible = true;
                LblApprovedBy1.Visible = true;
                TxtResignationNo.Text = MdlAuto.StrResignationNo;
                TxtResignationDate.Text = Convert.ToDateTime(SW.SWGet_Name("ResignationDate", "Tbl_ResignationForm", "ResignationNo", MdlAuto.StrResignationNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_ResignationForm", "ResignationNo", MdlAuto.StrResignationNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtSubject.Text = SW.SWGetTblFld("Subject", "Tbl_ResignationApproval", "ResignationNo", MdlAuto.StrResignationNo, "FirstLevelApprovalFlag", "1", "", "");
                richTxtDescription.Text = SW.SWGetTblFld("Description", "Tbl_ResignationApproval", "ResignationNo", MdlAuto.StrResignationNo, "FirstLevelApprovalFlag", "1", "", "");
                String Approved1 = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_ResignationApproval", "ResignationNo", MdlAuto.StrOTFormNo, "FirstLevelApprovalFlag", "1", "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_ResignationApproval", "ResignationNo", MdlAuto.StrResignationNo, "FirstLevelApprovalFlag", "1", "", "");
            }
            else if (MdlAuto.StrApprovalStage == "3rd Level")
            {
                txtApproved2.Text = EmployeeName;
                txtApproved2.Visible = true;
                txtRemark2.Visible = true;
                LblApprovedBy2.Visible = true;
                LblRemarksReson2.Visible = true;
                txtRemark1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved1.Visible = true;
                LblApprovedBy1.Visible = true;
                txtRemark.Visible = true;
                LblRemark3.Visible = true;
                TxtResignationNo.Text = MdlAuto.StrResignationNo;
                TxtResignationDate.Text = Convert.ToDateTime(SW.SWGet_Name("ResignationDate", "Tbl_ResignationForm", "ResignationNo", MdlAuto.StrResignationNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_ResignationForm", "ResignationNo", MdlAuto.StrResignationNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtSubject.Text = SW.SWGetTblFld("Subject", "Tbl_ResignationApproval", "ResignationNo", MdlAuto.StrResignationNo, "SecondLevelApprovalFlag", "1", "", "");
                richTxtDescription.Text = SW.SWGetTblFld("Description", "Tbl_ResignationApproval", "ResignationNo", MdlAuto.StrResignationNo, "SecondLevelApprovalFlag", "1", "", "");
                String Approved1 = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_ResignationApproval", "ResignationNo", MdlAuto.StrOTFormNo, "FirstLevelApprovalFlag", "1", "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_ResignationApproval", "ResignationNo", MdlAuto.StrResignationNo, "SecondLevelApprovalFlag", "1", "", "");
                String Approved2 = SW.SWGetTblFld("SecondLevelApprovedBy", "Tbl_ResignationApproval", "ResignationNo", MdlAuto.StrOTFormNo, "SecondLevelApprovalFlag", "1", "", "");
                String EmployeeCode2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved2);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode2);
                txtRemark2.Text = SW.SWGetTblFld("SecondLevelApprovalRemarks", "Tbl_ResignationApproval", "ResignationNo", MdlAuto.StrResignationNo, "SecondLevelApprovalFlag", "1", "", "");
            }            
        }
        private void CodeGen()
        {
            IntIncNo = SW.SWGetMaxCode("Tbl_ResignationApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtEntryNo.Text= Convert.ToString(String.Format("{0:D5}", IntIncNo));
            TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear1.Text = MdlAuto.StrAccYear;    
        }

        private void FrmResignationApproval_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    if (ChkFlag == true)
                    {
                        SW.SWFormKeyPress(this, e.KeyChar);
                    }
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
      
         private void BtnSubmit_Click(object sender, EventArgs e)
         {
             try
             {
                 //if (BtnSubmit.Text == "&Submit")
                 //{
                     StrAction = "Save";
                     CmbStatus.Text = "Not-Approved";
                 //}
                 
                 if (SW.ValidateForm(this))
                 {
                     //if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                     //{
                         ChangeRecord(StrAction);
                     //}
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

         private void FrmResignationApproval_FormClosing(object sender, FormClosingEventArgs e)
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
                 SW.SetFunctionalrights("HR", "Resignation Approval");
                 //FrmApprovalList ApprovalList = new FrmApprovalList();
                 //ApprovalList.ShowDialog();
                 //ApprovalList.BringToFront();
                 e.Cancel = true;
                // BtnCancel_Click("Cancel", e);                 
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
                     SW.SetFunctionalrights("HR", "Resignation Approval");
                     StrAction = "Cancel";
                     SW.SWFormButtonStatus(this, StrAction);
                     SW.SWCntrlsClear(this);
                     CmbStatus.SelectedIndex = -1;
                     this.Close();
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

         private void txtRemark_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 ChkFlag = false;
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtSubject_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 ChkFlag = false;
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void richTxtDescription_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 ChkFlag = false;
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtSubject_Leave(object sender, EventArgs e)
         {
             try
             {
                 ChkFlag = true;
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void richTxtDescription_Leave(object sender, EventArgs e)
         {
             try
             {
                 ChkFlag = true;
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void txtRemark_Leave(object sender, EventArgs e)
         {
             try
             {
                 ChkFlag = true;
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void BtnApproved_Click(object sender, EventArgs e)
         {
             try
             {
                 //if (BtnSubmit.Text == "&Submit")
                 //{
                 StrAction = "Save";
                 CmbStatus.Text = "Approved";
                 //}

                 if (SW.ValidateForm(this))
                 {
                     //if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                     //{
                     ChangeRecord(StrAction);
                     //}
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

         private void groupBox1_Enter(object sender, EventArgs e)
         {

         }

         private void DTP1_ValueChanged(object sender, EventArgs e)
         {
             TxtDtOfRel.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
         }

         private void TxtDtOfRel_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 int keyascii = 0;
                 keyascii = Convert.ToInt32(e.KeyChar);
                 if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                 {
                     if (SW.SWDateChar(keyascii) != 0)
                     {
                         SW.SWDate(keyascii, TxtDtOfRel);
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
    }
}
