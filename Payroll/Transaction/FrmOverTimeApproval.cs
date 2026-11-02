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
    public partial class FrmOverTimeApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true, FlagChk = true;
        DataTable dt = new DataTable();
        SqlCommand cmd;
        SqlDataReader TheReader;
        
        public FrmOverTimeApproval()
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

        private void FrmOverTimeApproval_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                StrAction = "Save";
                SW.SWGridColor(GrdOTProject);
                SW.SWRowHeaderNo(GrdOTProject);
                //SW.SWFormButtonStatus(this, "Save");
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
                InsertOTApproval(StrFlagtype);
            }           
        }

        private void InsertOTApproval(String Type)
        {
            DataTable Data = new DataTable();
            DataTable DataAllocate = new DataTable();
            DataRow Datarow = null;

            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_OTApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }

            Data.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            Data.Columns.Add(new DataColumn("OTFormNo", typeof(string)));
            Data.Columns.Add(new DataColumn("ProjectCode", typeof(string)));
            Data.Columns.Add(new DataColumn("OTHours", typeof(string)));
            Data.Columns.Add(new DataColumn("Reason", typeof(string)));
            Data.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdOTProject.Rows.Count - 1; i++)
            {
                Datarow = Data.NewRow();
                Datarow["EntryNo"] = TxtEntryNo.Text + '/' + TxtAccountYear1.Text;
                Datarow["OTFormNo"] = TxtOTFormNo.Text;
                Datarow["ProjectCode"] = GrdOTProject.Rows[i].Cells[0].Value;
                Datarow["OTHours"] = Convert.ToDateTime(GrdOTProject.Rows[i].Cells[2].Value).ToString("HH:mm");
                Datarow["Reason"] = GrdOTProject.Rows[i].Cells[3].Value;
                Datarow["SlNo"] = i + 1;
                Data.Rows.Add(Datarow);
                DataAllocate = Data;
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
                FirstLevelApprovedName = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedName = MdlAuto.StrUserName;
                ThirdLevelApprovedName = "";
                FirstLevelApprovalRemarks = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovalRemarks = txtRemark2.Text;
                ThirdLevelApprovalRemarks = "";
                FirstLevelApprovedDate = SW.SWGetTblFld("FirstLevelAppeovedDate", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "FirstLevelApprovalFlag", "1", "", "");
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
                FirstLevelApprovedName = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedName = SW.SWGetTblFld("SecondLevelApprovedBy", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovedName = MdlAuto.StrUserName;
                FirstLevelApprovedDate = SW.SWGetTblFld("FirstLevelAppeovedDate", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedDate = SW.SWGetTblFld("SecondLevelApprovedDate", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                FirstLevelApprovalRemarks = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovalRemarks = SW.SWGetTblFld("SecondLevelApprovalRemarks", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovalRemarks = "";
            }

            String Approvaltype = "";
            if (RdBtnPrior.Checked == true)
            {
                Approvaltype = "Prior Approval";
            }
            else
            {
                Approvaltype = "Emergency Purpose";
            }

            dt = BL.OTApproval(TxtEntryNo.Text + '/' + TxtAccountYear1.Text, TxtEntryDate.Text, TxtEntryNo.Text, TxtAccountYear1.Text,
                TxtOTFormNo.Text, TxtRequestDate.Text, TxtEmployeeCode.Text, TxtOTDate.Text,TxtHoursWorked.Text,Approvaltype,CmbCompansationType.Text,
                richTxtDescription.Text, FirstLevelFlag, FirstLevelApprovedName, FirstLevelApprovedDate, FirstLevelApprovalRemarks, SecondLevelFlag, SecondLevelApprovedName,
                SecondLevelApprovedDate, SecondLevelApprovalRemarks, ThirdLevelFlag, ThirdLevelApprovedName, ThirdLevelApprovedDate,
                ThirdLevelApprovalRemarks, Status, txtRemark.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"),
                Type, DataAllocate);
            StrErrorResult = BL.checkErrorinDatatable(dt);

            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlagChk = false;
                GrdOTProject.Rows.Clear();
                FlagChk = true;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                GrdOTProject.Rows.Clear();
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
            String StrEntryNo = "";
            int MaxIncNo = SW.SWGetMaxCode("Tbl_OTApproval", "IncNo", "", "OTFormNo", MdlAuto.StrOTFormNo, "") - 1;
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
                TxtOTFormNo.Text = MdlAuto.StrOTFormNo;
                TxtRequestDate.Text = Convert.ToDateTime(SW.SWGet_Name("RequestDate", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtOTDate.Text = Convert.ToDateTime(SW.SWGet_Name("OTDate", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo)).ToString("dd/MM/yyyy");
                TxtHoursWorked.Text = SW.SWGet_Name("HoursWorked", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo);
                richTxtDescription.Text = SW.SWGet_Name("Reason", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo);
                CmbCompansationType.Text = SW.SWGet_Name("CompensationType", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo);

                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.SelectOT(TxtOTFormNo.Text, "SelectDt");
                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GrdOTProject.Rows.Add();
                        GrdOTProject.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["ProjectCode"].ToString();
                        GrdOTProject.Rows[i].Cells[1].Value = SW.SWGet_Name("ProjectName", "ViwProjectMaster", "ProjectCode", SelectDtData.Rows[i]["ProjectCode"].ToString());
                        GrdOTProject.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["OTHours"].ToString();
                        GrdOTProject.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Reason"].ToString();
                    }
                }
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
                TxtOTFormNo.Text = MdlAuto.StrOTFormNo;
                TxtRequestDate.Text = Convert.ToDateTime(SW.SWGet_Name("RequestDate", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtOTDate.Text = Convert.ToDateTime(SW.SWGet_Name("OTDate", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo)).ToString("dd/MM/yyyy");
                TxtHoursWorked.Text = SW.SWGetTblFld("HoursWorked", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "FirstLevelApprovalFlag", "1", "", "");
                richTxtDescription.Text = SW.SWGetTblFld("Reason", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "FirstLevelApprovalFlag", "1", "", "");
                String Approved1 = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "FirstLevelApprovalFlag", "1", "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "FirstLevelApprovalFlag", "1", "", "");
                CmbCompansationType.Text = SW.SWGetTblFld("CompensationType", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "FirstLevelApprovalFlag", "1", "", "");
                StrEntryNo = SW.SWGetTblFld("EntryNo", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "IncNo", MaxIncNo.ToString(), "SecondLevelApprovalFlag", "0");
                DisplayDtTable(StrEntryNo, "SelectDt");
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
                TxtOTFormNo.Text = MdlAuto.StrOTFormNo;
                TxtRequestDate.Text = Convert.ToDateTime(SW.SWGet_Name("RequestDate", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtOTDate.Text = Convert.ToDateTime(SW.SWGet_Name("OTDate", "Tbl_OTRequest", "OTFormNo", MdlAuto.StrOTFormNo)).ToString("dd/MM/yyyy");
                TxtHoursWorked.Text = SW.SWGetTblFld("HoursWorked", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "SecondLevelApprovalFlag", "1", "", "");
                richTxtDescription.Text = SW.SWGetTblFld("Reason", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "SecondLevelApprovalFlag", "1", "", "");
                String Approved1 = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "FirstLevelApprovalFlag", "1", "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "SecondLevelApprovalFlag", "1", "", "");
                String Approved2 = SW.SWGetTblFld("SecondLevelApprovedBy", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "SecondLevelApprovalFlag", "1", "", "");
                String EmployeeCode2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved2);
                txtApproved2.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode2);
                txtRemark2.Text = SW.SWGetTblFld("SecondLevelApprovalRemarks", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "SecondLevelApprovalFlag", "1", "", "");
                CmbCompansationType.Text = SW.SWGetTblFld("CompensationType", "Tbl_OTApproval", "OTFormNo", MdlAuto.StrOTFormNo, "SecondLevelApprovalFlag", "1", "", "");
                StrEntryNo = SW.SWGetTblFld("EntryNo", "Tbl_OTApproval", "OTFormNo", TxtOTFormNo.Text, "IncNo", MaxIncNo.ToString(), "SecondLevelApprovalFlag", "1");
                DisplayDtTable(StrEntryNo, "SelectDt");
            }            
        }

        public void DisplayDtTable(String EntryNo, String Type)
        {
            DataTable SelectDtData = new DataTable();
            GrdOTProject.Rows.Clear();
            SelectDtData = BL.SelectOTApprovalDt(EntryNo, Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdOTProject.Rows.Add();
                    GrdOTProject.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["ProjectCode"].ToString();
                    GrdOTProject.Rows[i].Cells[1].Value = SW.SWGet_Name("ProjectName", "ViwProjectMaster", "ProjectCode", SelectDtData.Rows[i]["ProjectCode"].ToString());
                    GrdOTProject.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["OTHours"].ToString();
                    GrdOTProject.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Reason"].ToString();
                }
            }
        }

        private void CodeGen()
        {
            IntIncNo = SW.SWGetMaxCode("Tbl_OTApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtEntryNo.Text= Convert.ToString(String.Format("{0:D5}", IntIncNo));
            TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear1.Text = MdlAuto.StrAccYear;    
        }

        private void FrmOverTimeApproval_KeyPress(object sender, KeyPressEventArgs e)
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

         private void FrmOverTimeApproval_FormClosing(object sender, FormClosingEventArgs e)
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
                 //FrmApprovalList ApprovalList = new FrmApprovalList();
                 //ApprovalList.ShowDialog();
                 //ApprovalList.BringToFront();
                 //e.Cancel = true;
                 //BtnCancel_Click("Cancel", e);                 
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
                     //SW.SWFormButtonStatus(this, StrAction);
                     FlagChk = false;
                     GrdOTProject.Rows.Clear();
                     FlagChk = true;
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

         private void TxtHoursWorked_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 if (TxtHoursWorked.Text != "")
                 {
                     Double OtHours = 0.00;
                     String OldOtHours = "0.00";
                     OldOtHours = SW.SWGet_Name("HoursWorked", "Tbl_OTRequest", "OTFormNo", TxtOTFormNo.Text);
                     if (OldOtHours == "" || OldOtHours == null)
                     {
                         OldOtHours = "0.00";
                     }
                     string qry = null;
                     SqlConnection con = SW.SwotConnection();
                     con.Open();
                     qry = "select Ot from ViwOTHours Where WorkedDate='" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "' and EmployeeCode='" + TxtEmployeeCode.Text + "'";
                     cmd = new SqlCommand(qry, con);
                     TheReader = cmd.ExecuteReader();
                     if (TheReader.Read())
                     {
                         if (Convert.ToString(TheReader[0].ToString()) == null || Convert.ToString(TheReader[0].ToString()) == "")
                         {
                             OtHours = 0.00;
                         }
                         else
                         {
                             OtHours = Convert.ToDouble(TheReader[0].ToString());
                         }
                         if (OtHours < 0.83)
                         {
                             OtHours = 0.00;
                         }
                         else if (OtHours >= 0.83 && OtHours < 1.83)
                         {
                             OtHours = 1;
                         }
                         else if (OtHours >= 1.83 && OtHours < 2.83)
                         {
                             OtHours = 2;
                         }
                         else if (OtHours >= 2.83 && OtHours < 3.83)
                         {
                             OtHours = 3;
                         }
                         else if (OtHours >= 3.83 && OtHours < 4.83)
                         {
                             OtHours = 4;
                         }
                         else if (OtHours >= 4.83 && OtHours < 5.83)
                         {
                             OtHours = 5;
                         }
                         else if (OtHours >= 5.83 && OtHours < 6.83)
                         {
                             OtHours = 6;
                         }
                         else if (OtHours >= 6.83 && OtHours < 7.83)
                         {
                             OtHours = 7;
                         }
                         else if (OtHours >= 7.83 && OtHours < 8.83)
                         {
                             OtHours = 8;
                         }
                         else if (OtHours >= 8.83 && OtHours < 9.83)
                         {
                             OtHours = 9;
                         }
                         else if (OtHours >= 9.83 && OtHours < 10.83)
                         {
                             OtHours = 10;
                         }
                         else if (OtHours >= 10.83 && OtHours < 11.83)
                         {
                             OtHours = 11;
                         }
                         else if (OtHours >= 11.83 && OtHours < 12.83)
                         {
                             OtHours = 12;
                         }
                         else if (OtHours >= 12.83 && OtHours < 13.83)
                         {
                             OtHours = 13;
                         }
                         else if (OtHours >= 13.83 && OtHours < 14.83)
                         {
                             OtHours = 14;
                         }
                         else if (OtHours >= 14.83 && OtHours < 15.83)
                         {
                             OtHours = 15;
                         }
                         else if (OtHours >= 15.83 && OtHours < 16.83)
                         {
                             OtHours = 16;
                         }
                         else if (OtHours >= 16.83 && OtHours < 17.83)
                         {
                             OtHours = 17;
                         }
                         else if (OtHours >= 17.83 && OtHours < 18.83)
                         {
                             OtHours = 18;
                         }
                         else if (OtHours >= 18.83 && OtHours < 19.83)
                         {
                             OtHours = 19;
                         }
                         else if (OtHours >= 19.83 && OtHours < 20.83)
                         {
                             OtHours = 20;
                         }
                         else if (OtHours >= 20.83 && OtHours < 21.83)
                         {
                             OtHours = 21;
                         }
                         else if (OtHours >= 21.83 && OtHours < 22.83)
                         {
                             OtHours = 22;
                         }
                         else if (OtHours >= 22.83 && OtHours < 23.83)
                         {
                             OtHours = 23;
                         }
                         else if (OtHours >= 23.83)
                         {
                             OtHours = 24;
                         }
                     }
                     TheReader.Close();
                     con.Close();
                     if (FlagChk == true)
                     {
                         if (Convert.ToDouble(TxtHoursWorked.Text) > (OtHours + Convert.ToDouble(OldOtHours)))
                         {
                             MessageBox.Show("OT Claim can not be grater then OT Hours:" + OtHours, CompanyName);
                             TxtHoursWorked.Text = "";
                             for (int i = 0; i < GrdOTProject.RowCount - 1; i++)
                             {
                                 GrdOTProject.Rows[i].Cells[2].Value = "00:00";
                             }
                         }
                         else
                         {
                             TxtHoursWorked.Text = Math.Round(Convert.ToDouble(TxtHoursWorked.Text), 0).ToString();
                         }
                     }
                 }
                 //if (TxtHoursWorked.Text != "")
                 //{
                 //    if (Convert.ToDouble(TxtHoursWorked.Text) < 8)
                 //    {
                 //        CmbCompansationType.Text = "Paid Over Time";
                 //    }
                 //    else
                 //    {
                 //        CmbCompansationType.Text = "Compensatory Time Off";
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

         private void CmbCompansationType_SelectedIndexChanged(object sender, EventArgs e)
         {
             try
             {
                 if (TxtHoursWorked.Text != "")
                 {
                     if (Convert.ToDouble(TxtHoursWorked.Text) < 8)
                     {
                         if (CmbCompansationType.Text == "Compensatory Time Off")
                         {
                             MessageBox.Show("Less then 8 Hours allow Paid Over Time only", CompanyName);
                             CmbCompansationType.Text = "Paid Over Time";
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

         private void TxtHoursWorked_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 //SW.SWNumeric(TxtHoursWorked.Text, e);
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void BtnApproed_Click(object sender, EventArgs e)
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

         private void TxtOTDate_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 if (TxtOTDate.Text != "")
                 {
                     String FirstIn = "", LastOut = "", WorkedHrs = "";
                     FirstIn = SW.SWGetTblFld("FirstInTime", "Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy"), "EmployeeCode", TxtEmployeeCode.Text, "", "");
                     LastOut = SW.SWGetTblFld("LastOutTime", "Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy"), "EmployeeCode", TxtEmployeeCode.Text, "", "");
                     WorkedHrs = SW.SWGetTblFld("WorkingHours", "Tbl_Attendance", "AttendanceDate", Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy"), "EmployeeCode", TxtEmployeeCode.Text, "", "");
                     if (FirstIn != "")
                     {
                         TxtAttendanceIn.Text = FirstIn.Substring(0, 5);
                     }
                     if (LastOut != "")
                     {
                         TxtAttendanceOut.Text = LastOut.Substring(0, 5);
                     }
                     if (WorkedHrs != "")
                     {
                         TxtWorkedHrs.Text = WorkedHrs.Substring(0, 5);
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

         private void TxtHoursWorked_Validated(object sender, EventArgs e)
         {
             //try
             //{
             //    if (TxtHoursWorked.Text != "")
             //    {
             //        Double OtHours = 0.00;
             //        string qry = null;
             //        SqlConnection con = new SqlConnection();
             //        con.Open();
             //        qry = "Select ROUND(SUM(CAST(SUBSTRING(ToalOTHours,0,3) as numeric(18,2))+CAST(SUBSTRING(ToalOTHours,4,3) as numeric(18,2))/60),2) Ot From Tbl_DailyTimeSheetHt Where WorkedDate='" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "' and EmployeeCode='" + TxtEmployeeCode.Text + "'";
             //        cmd = new SqlCommand(qry, con);
             //        TheReader = cmd.ExecuteReader();
             //        if (TheReader.Read())
             //        {
             //            if (Convert.ToString(TheReader[0].ToString()) == null || Convert.ToString(TheReader[0].ToString()) == "")
             //            {
             //                OtHours = 0.00;
             //            }
             //            else
             //            {
             //                OtHours = Convert.ToDouble(TheReader[0].ToString());
             //            }
             //            if (OtHours < 0.92)
             //            {
             //                OtHours = 0.00;
             //            }
             //            else if (OtHours >= 0.92 && OtHours < 1.92)
             //            {
             //                OtHours = 1;
             //            }
             //            else if (OtHours >= 1.92 && OtHours < 2.92)
             //            {
             //                OtHours = 2;
             //            }
             //            else if (OtHours >= 2.92 && OtHours < 3.92)
             //            {
             //                OtHours = 3;
             //            }
             //            else if (OtHours >= 3.92 && OtHours < 4.92)
             //            {
             //                OtHours = 4;
             //            }
             //            else if (OtHours >= 4.92 && OtHours < 5.92)
             //            {
             //                OtHours = 5;
             //            }
             //            else if (OtHours >= 5.92 && OtHours < 6.92)
             //            {
             //                OtHours = 6;
             //            }
             //            else if (OtHours >= 6.92 && OtHours < 7.92)
             //            {
             //                OtHours = 7;
             //            }
             //            else if (OtHours >= 7.92 && OtHours < 8.92)
             //            {
             //                OtHours = 8;
             //            }
             //            else if (OtHours >= 8.92 && OtHours < 9.92)
             //            {
             //                OtHours = 9;
             //            }
             //            else if (OtHours >= 9.92 && OtHours < 10.92)
             //            {
             //                OtHours = 10;
             //            }
             //            else if (OtHours >= 10.92 && OtHours < 11.92)
             //            {
             //                OtHours = 11;
             //            }
             //            else if (OtHours >= 11.92 && OtHours < 12.92)
             //            {
             //                OtHours = 12;
             //            }
             //            else if (OtHours >= 12.92 && OtHours < 13.92)
             //            {
             //                OtHours = 13;
             //            }
             //            else if (OtHours >= 13.92 && OtHours < 14.92)
             //            {
             //                OtHours = 14;
             //            }
             //            else if (OtHours >= 14.92 && OtHours < 15.92)
             //            {
             //                OtHours = 15;
             //            }
             //            else if (OtHours >= 15.92 && OtHours < 16.92)
             //            {
             //                OtHours = 16;
             //            }
             //            else if (OtHours >= 16.92 && OtHours < 17.92)
             //            {
             //                OtHours = 17;
             //            }
             //            else if (OtHours >= 17.92 && OtHours < 18.92)
             //            {
             //                OtHours = 18;
             //            }
             //            else if (OtHours >= 18.92 && OtHours < 19.92)
             //            {
             //                OtHours = 19;
             //            }
             //            else if (OtHours >= 19.92 && OtHours < 20.92)
             //            {
             //                OtHours = 20;
             //            }
             //            else if (OtHours >= 20.92 && OtHours < 21.92)
             //            {
             //                OtHours = 21;
             //            }
             //            else if (OtHours >= 21.92 && OtHours < 22.92)
             //            {
             //                OtHours = 22;
             //            }
             //            else if (OtHours >= 22.92 && OtHours < 23.92)
             //            {
             //                OtHours = 23;
             //            }
             //            else if (OtHours >= 23.92)
             //            {
             //                OtHours = 24;
             //            }
             //        }
             //        TheReader.Close();
             //        con.Close();
             //        if (Convert.ToDouble(TxtHoursWorked.Text) > OtHours)
             //        {
             //            MessageBox.Show("OT Claim can not be grater then OT Hours:" + OtHours, CompanyName);
             //            TxtHoursWorked.Text = "";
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

         private void GrdOTProject_CellEnter(object sender, DataGridViewCellEventArgs e)
         {
             try
             {
                 if (GrdOTProject.RowCount > 1)
                 {
                     LblDeleteRow.Visible = true;
                 }
                 else
                 {
                     LblDeleteRow.Visible = false;
                 }
                 LblInsertRow.Visible = true;

                 if (Convert.ToString(GrdOTProject.CurrentRow.Cells[0].Value) == "" || GrdOTProject.CurrentRow.Cells[0].Value == null)
                 {
                     GrdOTProject.CurrentRow.Cells[2].ReadOnly = true;
                     GrdOTProject.CurrentRow.Cells[3].ReadOnly = true;
                 }
                 else
                 {
                     GrdOTProject.CurrentRow.Cells[2].ReadOnly = false;
                     GrdOTProject.CurrentRow.Cells[3].ReadOnly = false;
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

         private void GrdOTProject_CellLeave(object sender, DataGridViewCellEventArgs e)
         {
             try
             {
                 LblHelp1.Visible = false;
                 LblInsertRow.Visible = false;
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdOTProject_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 if (e.KeyCode == Keys.Enter)
                 {
                     e.SuppressKeyPress = true;
                     SW.SWGridLastColRowGen(GrdOTProject, 0, 13);
                 }
                 if (e.KeyCode == Keys.F2)
                 {
                     SW.STRowDelete(GrdOTProject);
                 }
                 else if (e.KeyCode == Keys.F3)
                 {
                     DataGridViewRow DataGrid = new DataGridViewRow();
                     GrdOTProject.Rows.Insert(GrdOTProject.CurrentRow.Index, DataGrid);
                 }
                 SW.SWRowHeaderNo(GrdOTProject);
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdOTProject_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
         {
             try
             {
                 SW.SWRowHeaderNo(GrdOTProject);
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdOTProject_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
         {
             try
             {
                 SW.SWRowHeaderNo(GrdOTProject);
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdOTProject_CellValidated(object sender, DataGridViewCellEventArgs e)
         {
             try
             {
                 int IntTotalHours = 0, IntTotalMin = 0;
                 String StrTotalHours = "00:00", StrTotalMin = "00:00", StrTotalOTHours = "00:00";
                 for (int i = 0; i < GrdOTProject.RowCount - 1; i++)
                 {
                     int IntDecimalPlace;
                     String StrWorkedTime = Convert.ToDateTime(GrdOTProject.Rows[i].Cells[2].Value).ToString("HH:mm");
                     string[] ArrWorkedTime = StrWorkedTime.Split(':');
                     IntDecimalPlace = Convert.ToInt16(ArrWorkedTime[1]);
                     if (Convert.ToDouble(ArrWorkedTime[0]) > 24)
                     {
                         MessageBox.Show("Worked Hours can not be greater then 24 Hours", SW.strCompanyName);
                         GrdOTProject.Rows[i].Cells[2].Value = "";
                         return;
                     }
                     IntTotalMin = IntTotalMin + IntDecimalPlace;
                     IntTotalHours = IntTotalHours + Convert.ToInt16(ArrWorkedTime[0]);
                     if (IntTotalMin > 59)
                     {
                         IntTotalHours = IntTotalHours + IntTotalMin / 60;
                         IntTotalMin = IntTotalMin % 60;
                     }
                     if (IntTotalHours > 24)
                     {
                         MessageBox.Show("Total Worked Hours can not be greater then 24 Hours", SW.strCompanyName);
                         GrdOTProject.Rows[i].Cells[2].Value = "00:00";
                         IntTotalHours = IntTotalHours - Convert.ToInt16(ArrWorkedTime[0]);
                         return;
                     }
                     if (IntTotalHours.ToString().Length == 1)
                     {
                         StrTotalHours = Convert.ToString(String.Format("{0:D2}", IntTotalHours));
                     }
                     else
                     {
                         StrTotalHours = IntTotalHours.ToString();
                     }
                     if (IntTotalMin.ToString().Length == 1)
                     {
                         StrTotalMin = Convert.ToString(String.Format("{0:D2}", IntTotalMin));
                     }
                     else
                     {
                         StrTotalMin = IntTotalMin.ToString();
                     }
                     if (IntTotalMin > 0)
                     {
                         StrTotalOTHours = StrTotalHours.ToString() + ":" + StrTotalMin.ToString();
                     }
                     else
                     {
                         StrTotalOTHours = StrTotalHours.ToString() + ":00";
                     }
                     TxtHoursWorked.Text = (Convert.ToDouble(StrTotalOTHours.Substring(0, 2)) + Math.Round((Convert.ToDouble(StrTotalOTHours.Substring(3, 2)) / 60), 2)).ToString();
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

         private void TxtWorkedHrs_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 if (TxtWorkedHrs.Text.Length == 5)
                 {
                     DateTime WorkedHrs = Convert.ToDateTime("01/01/2013 " + TxtWorkedHrs.Text);
                     String NormalWorkedHrs = SW.SWGet_Name("NormalWorkingHours", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                     DateTime NormalHrs = Convert.ToDateTime("01/01/2013 ");
                     if (NormalWorkedHrs != "")
                     {
                         NormalHrs = Convert.ToDateTime(Convert.ToDateTime(NormalHrs).ToString("dd/MM/yyyy") + " " + NormalWorkedHrs);
                     }
                     TimeSpan OThrs = WorkedHrs - NormalHrs;
                     TxtOTHours.Text = OThrs.ToString().Substring(0, 5);
                     if (OThrs.ToString().Substring(0, 1) == "-")
                     {
                         TxtOTHours.Text = "00:00";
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
    }
}
