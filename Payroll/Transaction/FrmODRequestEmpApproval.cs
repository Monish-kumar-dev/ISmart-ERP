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
    public partial class FrmODRequestEmpApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;
        int MaxPerDay = 0, MaxPerMinutes = 0, MaxPerSinglePer = 0;
        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        String data = "0";


        public FrmODRequestEmpApproval(string EntryNo = "")
        {
            InitializeComponent();
            if (!String.IsNullOrEmpty(EntryNo))
            {
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                String EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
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
                TxtRequestNo.Text = EntryNo;
                string date = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "viwODReqApprovalCout", "EntryNo", TxtRequestNo.Text)).ToString("dd/MM/yyyy");
                TxtEntryDAte.Text = date;
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "viwODReqApprovalCout", "EntryNo", TxtRequestNo.Text);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "viwODReqApprovalCout", "EntryNo", TxtRequestNo.Text);

                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.SelectODRequest(EntryNo, "", "", "", "", "SelectOD");
                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        String[] StrLeaveRequestNo = SelectDtData.Rows[i]["EntryNo"].ToString().Split('/');
                        //TxtRequestNo.Text = StrLeaveRequestNo[0];
                        TxtAccountYear.Text = StrLeaveRequestNo[1];
                        TxtEntryDAte.Text = Convert.ToDateTime(SelectDtData.Rows[i]["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                       // TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                        TxtEmployeeCode.Text = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                       
                        TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                        TxtDesignationCode.Text = SelectDtData.Rows[i]["DesignationCode"].ToString();
                        TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", SelectDtData.Rows[i]["DesignationCode"].ToString());

                        DTP1.Text = SelectDtData.Rows[i]["FromDate"].ToString();
                        DTP2.Text = SelectDtData.Rows[i]["ToDate"].ToString();
                        TXtNoofDay.Text = SelectDtData.Rows[i]["NoOfDays"].ToString();

                        CmbNoonType.Text = SelectDtData.Rows[i]["NoonType"].ToString();
                        CmbNoonTypeTo.Text = SelectDtData.Rows[i]["NoonTypeTo"].ToString();
                        richTxtDescription.Text = SelectDtData.Rows[i]["Reason"].ToString();
                        CmbType.Text = SelectDtData.Rows[i]["OType"].ToString();
                    }
                }
                data = "1";
            }
    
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

        private void CodeGen()
        {
            IntIncNo = SW.SWGetMaxCode("Tbl_ODApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo));
            TextEntry.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;    
        }

        private void FrmPermissionRequestEmp_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("HR", "OD Approval");
                SW.SWFormColor(this);
                StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillApproval();
                TextEntry.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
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
                TxtRequestNo.Text = MdlAuto.StrRequestNo;
                TxtEntryDAte.Text = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);

                DTP1.Text = SW.SWGet_Name("FromDate", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                DTP2.Text = SW.SWGet_Name("ToDate", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                TXtNoofDay.Text = SW.SWGet_Name("NoOfDays", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);

                CmbNoonType.Text = SW.SWGet_Name("NoonType", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                CmbNoonTypeTo.Text = SW.SWGet_Name("NoonTypeTo", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                richTxtDescription.Text = SW.SWGet_Name("Reason", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                CmbType.Text = SW.SWGet_Name("OType", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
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
                TxtRequestNo.Text = MdlAuto.StrRequestNo;
                TxtEntryDAte.Text = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);

                DTP1.Text = SW.SWGet_Name("FromDate", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                DTP2.Text = SW.SWGet_Name("ToDate", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                TXtNoofDay.Text = SW.SWGet_Name("NoOfDays", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);

                CmbNoonType.Text = SW.SWGet_Name("NoonType", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                CmbNoonTypeTo.Text = SW.SWGet_Name("NoonTypeTo", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                richTxtDescription.Text = SW.SWGet_Name("Reason", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                CmbType.Text = SW.SWGet_Name("OType", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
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
                TxtRequestNo.Text = MdlAuto.StrRequestNo;
                TxtEntryDAte.Text = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);

                DTP1.Text = SW.SWGet_Name("FromDate", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                DTP2.Text = SW.SWGet_Name("ToDate", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                TXtNoofDay.Text = SW.SWGet_Name("NoOfDays", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);

                CmbNoonType.Text = SW.SWGet_Name("NoonType", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                CmbNoonTypeTo.Text = SW.SWGet_Name("NoonTypeTo", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                richTxtDescription.Text = SW.SWGet_Name("Reason", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
                CmbType.Text = SW.SWGet_Name("OType", "Tbl_ODRequest", "EntryNo", MdlAuto.StrRequestNo);
            }
        }
        private void UserProfile()
        {
            TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
            TxtEmployeeName.Text = MdlAuto.StrLoginEmployeeName;
            TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
            TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);

        }
        private void FrmPermissionRequestEmp_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmPermissionRequestEmp_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SW.SetFunctionalrights("HR", "OD Approval");
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertPermissionApproval(StrFlagtype);
            }  
        }
        private void InsertPermissionApproval(String StrFlagtype)
        {
            if (StrFlagtype == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_PermissionApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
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


            String Employeecode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmployeeCode.Text);
         
            FirstLevelApprovedName = txtApproved1.Text;
            dt = BL.ODApproval(TxtEntryNo.Text + '/' + TxtAccountYear.Text, TextEntry.Text, TxtEntryNo.Text, TxtAccountYear.Text,
                TxtRequestNo.Text, TxtEntryDAte.Text, 
                //TxtEmployeeCode.Text,
                Employeecode,
                TxtDesignationCode.Text, DTP1.Text, DTP2.Text,
                TXtNoofDay.Text, CmbNoonType.Text, CmbNoonTypeTo.Text, richTxtDescription.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), CmbType.Text,
                FirstLevelFlag, FirstLevelApprovedName, FirstLevelApprovedDate,
                FirstLevelApprovalRemarks, SecondLevelFlag, SecondLevelApprovedName, SecondLevelApprovedDate, SecondLevelApprovalRemarks,
                ThirdLevelFlag, ThirdLevelApprovedName, ThirdLevelApprovedDate, ThirdLevelApprovalRemarks, Status, txtRemark.Text,
                MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), StrFlagtype, 0);
            StrErrorResult = BL.checkErrorinDatatable(dt);

            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "OD Approval");
                StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                CmbStatus.SelectedIndex = -1;
                CodeGen();
                //  this.Close();
            }
            if (data == "1")
            {
                this.Close();
                DataSet DS = new DataSet();
                string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                DS = BL.SelectDOC(s);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    FrmDocTypeRpt PurchaseNew1 = new FrmDocTypeRpt();
                    PurchaseNew1.Show();
                    PurchaseNew1.BringToFront();
                }
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        private void InsertPermission(String Type)
        {
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_ODRequest", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtRequestNo.Text = "REQ" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }
            String Employeecode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmployeeCode.Text);
           

            dt = BL.ODRequest(TxtRequestNo.Text + '/' + TxtAccountYear.Text, TxtEntryDAte.Text, Convert.ToString(IntIncNo),TxtAccountYear.Text,
                // TxtEmployeeCode.Text, 
                Employeecode,
                 TxtDesignationCode.Text, DTP1.Text,
                DTP2.Text, TXtNoofDay.Text, CmbNoonType.Text, CmbNoonTypeTo.Text, richTxtDescription.Text, Type,MdlAuto.StrUserName,
                MdlAuto.StrUserName,Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), CmbType.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User OD Request");
                    UserProfile();
                }
                else
                {
                    SW.SetFunctionalrights("HR", "OD Request");
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbType.SelectedIndex = -1;
                CodeGen();
                TxtEmployeeCode.Focus();
                TxtEntryDAte.Enabled = true;
                DTP1.Enabled = true;
                if (MdlAuto.UserProfileActivated == 1)
                {
                    SW.SetFunctionalrights("User Profile", "User OD Request");
                    UserProfile();
                }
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
                    if (SW.ChkReverseData("This Request", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text + '/' + TxtAccountYear.Text, "", "", "Approval") == false)
                    {
                        return;
                    }
                }
                if (SW.ValidateForm(this))
                {
                  
                    if (MessageBox.Show(" Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                //case "PermissionRequestEmp":
                //    String StrSql = "", Where = "Where";
                    
                //        StrSql = "Select Distinct EntryNo,EntryDate From Tbl_ODRequest where AccountYear='" + MdlAuto.StrAccYear + "'";
                //        Where = "where";
                    
                //        StrSql = "Select Distinct EntryNo,EntryDate From Tbl_ODRequest Where RequestDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and AccountYear='" + MdlAuto.StrAccYear + "'";
                   
                //    SW.SWComSearch(StrSql, "PermissionRequestEmp", "RequestNo", "RequestDate", this, "" + Where + "", "Request No", "Request Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;

                case "Employee":
                    SW.SWComSearch("Select Distinct EmployeeCode,EmployeeName From Tbl_EmployeeMaster Where WorkingStatus='Active'", "Employee", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                //case "PermissionRequestEmp":
                //   // TxtSRequestNo.Text = FrmView.listvar;
                //    break;

                case "Employee":
                   
                    TxtEmployeeCode.Text = FrmView.listvar;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                    TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                    TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);
                    CmbType.SelectedIndex = 0;
                 
                    break;
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
          
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            
            
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
        //    try
        //    {
        //        TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
           
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
          
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
           
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
           
        }

        private void TxtSRequestNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PermissionRequestEmp");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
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

        private void TxtSRequestNo_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtSRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PermissionRequestEmp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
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

        private void TxtSRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PermissionRequestEmp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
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

        private void TxtSRequestNo_Leave(object sender, EventArgs e)
        {
        }

        private void TxtSRequestNo_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    SW.SWCntrlsClear(this);
            //    CodeGen();
            //    GrdPermissionForm.AutoGenerateColumns = false;
            //    FillGrid1();
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdPermissionForm_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdPermissionForm.CurrentCell.ColumnIndex == 6)
            //        {
            //            FrmPermissionRequestEmp_Activated("", e);
            //            if (MdlAuto.UserProfileActivated == 1)
            //            {
            //                SW.SetFunctionalrights("User Profile", "User OD Request");
            //            }
            //            else
            //            {
            //                SW.SetFunctionalrights("HR", "OD Request");
            //            }
            //            StrAction = "Update";
            //            DisplayHtTable(Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value), "Select");
            //            TpPermissionForm.SelectedTab = Add;
            //            TxtEmployeeCode.Focus();
            //            TxtEntryDAte.Enabled = false;
            //            TxtRequestDate.Enabled = false;
            //            DTP1.Enabled = false;
            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdPermissionForm.CurrentCell.ColumnIndex == 7)
            //        {
            //            FrmPermissionRequestEmp_Activated("", e);
            //            if (MdlAuto.UserProfileActivated == 1)
            //            {
            //                SW.SetFunctionalrights("User Profile", "User OD Request");
            //            }
            //            else
            //            {
            //                SW.SetFunctionalrights("HR", "OD Request");
            //            }
            //            if (MdlAuto.StrDelete == "0")
            //            {
            //                MessageBox.Show("Delete not allowed", CompanyName);
            //                return;
            //            }
            //            if (SW.ChkReverseData("This Permission", "Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(GrdPermissionForm.CurrentRow.Cells[3].Value).ToString("yyyy-MM-dd"), "", "", "Attendance") == false)
            //            {
            //                return;
            //            }
            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.SelectPermission(Convert.ToString(GrdPermissionForm.CurrentRow.Cells[0].Value), "", "", "", "", "Delete");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }
            //                FillGrid();
            //                TxtRequestDate.Enabled = true;
            //                DTP1.Enabled = true;
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdPermissionForm_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                //SW.SWRowHeaderNo(GrdPermissionForm);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPermissionForm_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                //SW.SWRowHeaderNo(GrdPermissionForm);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpPermissionForm_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpPermissionForm.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        CodeGen();
                        StrAction = "Save";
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

        private void FillGrid()
        {
           
        }
        private void FillGrid1()
        {
           
            
        }

        public void DisplayHtTable(String RequestNo, String Type)
        {
            //DataTable SelectDtData = new DataTable();
            //SelectDtData = BL.SelectPermission(RequestNo, "", "", "", "", Type);
            //if (SelectDtData.Rows.Count > 0)
            //{
            //    for (int i = 0; i < SelectDtData.Rows.Count; i++)
            //    {
            //        String[] StrLeaveRequestNo = SelectDtData.Rows[i]["RequestNo"].ToString().Split('/');
            //        TxtRequestNo.Text = StrLeaveRequestNo[0];
            //        TxtAccountYear.Text = StrLeaveRequestNo[1];
            //        TxtRequestDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["RequestDate"].ToString()).ToString("dd/MM/yyyy");
            //        TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
            //        TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
            //        TxtDesignationCode.Text = SelectDtData.Rows[i]["DesignationCode"].ToString();
            //        TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", SelectDtData.Rows[i]["DesignationCode"].ToString());
            //        if (SelectDtData.Rows[i]["LastPermissionDate"].ToString() == "" || SelectDtData.Rows[i]["LastPermissionDate"].ToString() == null)
            //        {
            //            TxtLastPermissionDate.Text = "";
            //        }
            //        else
            //        {
            //            TxtLastPermissionDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LastPermissionDate"].ToString()).ToString("dd/MM/yyyy");
            //        }
            //        TxtFromTime.Text = SelectDtData.Rows[i]["FromTime"].ToString();
            //        TxtToTime.Text = SelectDtData.Rows[i]["ToTime"].ToString();
            //        TxtTotHours.Text = SelectDtData.Rows[i]["TotalHours"].ToString();
            //        richTxtDescription.Text = SelectDtData.Rows[i]["Reason"].ToString();
            //        CmbType.Text = SelectDtData.Rows[i]["PermissionType"].ToString();
            //        TxtEntryDAte.Text = Convert.ToDateTime(SelectDtData.Rows[i]["EntryDatenew"].ToString()).ToString("dd/MM/yyyy");
            //    }
            //}
        }

        private void FrmPermissionRequestEmp_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Permission Form", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Permission Form", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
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

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                //String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                //con = SW.SwotConnection();

                //dt = BL.SelectPermission("", "", "", "", TxtEmployeeCode.Text, "CmbSelectedIndexChanged");
                ////string _sql = "select count(*) Counts from ViwPermiossionDet where EmployeeCode='" + EmployeeCode + "' and Month(RequestDate)=Month(GetDate()) And PermissionType='Personal'";               
                ////cmd = new SqlCommand(_sql, con);
                //int _Counts = Convert.ToInt32(dt.Rows[0][0].ToString());  
                //Double Count = 0;
                //if (SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Permission Count") == "")
                //{
                //    Count = 0;
                //}
                //else
                //{
                //    Count = Convert.ToDouble(SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request"));
                //}
                //if (CmbType.Text == "Personal")
                //{
                //    if (_Counts >= Count)
                //    {
                //        MessageBox.Show("Maximum " + Count + " Permission allowed per month", CompanyName);
                //        CmbType.SelectedIndex = -1;
                //        this.Close();
                //    }
                //}
                //if (CmbType.Text == "Personal")
                //{
                //    if (TxtFromTime.Text != "" && TxtToTime.Text != "")
                //    {
                //        if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 0 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                //        {
                //            TxtTotHours.Text = "02:00";
                //        }
                //        else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) == 0 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                //        {
                //            TxtTotHours.Text = "01:00";
                //        }
                //    }
                //}
                //else
                //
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

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtEntryDAte.Text == "")
                {
                    MessageBox.Show("Entry Date should not be empty");
                    return;
                }
                if (MdlAuto.UserProfileActivated == 0)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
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

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS6, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (TxtEntryDAte.Text == "")
                        {
                            MessageBox.Show("Entry Date should not be empty");
                            return;
                        }
                        if (MdlAuto.UserProfileActivated == 0)
                        {
                            Callsearch("Employee");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
                            FrmV.ShowDialog(this);
                        }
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtEntryDAte.Text == "")
                    {
                        MessageBox.Show("Entry Date should not be empty");
                        return;
                    }
                    if (MdlAuto.UserProfileActivated == 0)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ODRequestEmp");
                        FrmV.ShowDialog(this);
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

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRequestDate_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtRequestDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtEntryDAte);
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

        private void CmbNoonTypeTo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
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

        private void CmbNoonTypeTo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void CmbNoonTypeTo_SelectedIndexChanged(object sender, EventArgs e)
        {

            try
            {
                if (DTP1.Text != "" && DTP2.Text != "")
                {
                    if (DTP1.Text.Length == 10 && DTP2.Text.Length == 10)
                    {

                        //DataTable DtDataBetween = new DataTable();
                        //DataTable DtDataBetween1 = new DataTable();
                        //DtDataBetween = BL.SelectNoofDays(Convert.ToDateTime(DTP1.Text), Convert.ToDateTime(DTP2.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy"), "GetLeave");
                        //DtDataBetween1 = BL.SelectNoofDays(Convert.ToDateTime(DTP1.Text), Convert.ToDateTime(DTP2.Text), TxtEmployeeCode.Text, CmbNoonTypeTo.Text, Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy"), "GetLeave");
                        //if (DtDataBetween.Rows.Count == 0 && DtDataBetween1.Rows.Count == 0)  //Inbetween Dates Is true///
                        //{
                            ///calcute the No of Days///
                            DateTime date = new DateTime();
                            DateTime date2 = new DateTime();
                            date = Convert.ToDateTime(DTP1.Text);
                            date2 = Convert.ToDateTime(DTP2.Text);

                            List<DateTime> GetallDates = new List<DateTime>();

                            int starting = date.Day;
                            int ending = date2.Day;
                            for (DateTime i = date; i <= date2; i = i.AddDays(1))
                            {
                                GetallDates.Add(i);
                            }
                            Double DayCount = GetallDates.Count;
                            if (CmbNoonType.Text == "AN")
                            {
                                DayCount = DayCount - 0.5;
                            }
                            if (CmbNoonTypeTo.Text == "FN")
                            {
                                DayCount = DayCount - 0.5;
                            }
                            TXtNoofDay.Text = DayCount.ToString();
                            ////end----
                        //}
                        //else
                        //{
                        //    DataTable DtData = new DataTable();
                        //    DtData = BL.SelectNoofDays(Convert.ToDateTime(DTP1.Text), Convert.ToDateTime(DTP2.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, TxtEmployeeCode.Text, "NoofDays");
                        //    if (DtData.Rows.Count > 0)
                        //    {
                        //        TXtNoofDay.Text = DtData.Rows[0][0].ToString();
                        //    }
                        //    else
                        //    {
                        //        TXtNoofDay.Text = "0";
                        //    }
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

        private void BtnSubmit_Click_1(object sender, EventArgs e)
        {
            StrAction = "Save";
            CmbStatus.Text = "Not-Approved";
            if (SW.ValidateForm(this))
            {
                ChangeRecord(StrAction);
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
                    if (CmbType.Text == "Local" && CmbStatus.Text == "Approved")
                    {
                        if (MessageBox.Show("Do you want to Approve", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    else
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

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "OD Approval");
                    StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, StrAction);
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

    }
}
