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
    public partial class FrmPermissionApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;
        DataTable dt = new DataTable();
        String data = "0";
        public FrmPermissionApproval(string LeaverequestNo = "")
        {
            InitializeComponent();
            if (!String.IsNullOrEmpty(LeaverequestNo))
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
                TxtRequestNo.Text = LeaverequestNo;
                string date = Convert.ToDateTime(SW.SWGet_Name("RequestDate", "viwPermissionReqApprovalCout", "RequestNo", TxtRequestNo.Text)).ToString("dd/MM/yyyy");
                TxtRequestDate.Text = date;
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "viwPermissionReqApprovalCout", "RequestNo", TxtRequestNo.Text);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "viwPermissionReqApprovalCout", "RequestNo", TxtRequestNo.Text);
               
                DataTable Dt1 = new DataTable();
                Dt1 = BL.SelectLeaveApproval(TxtRequestNo.Text, "SelectPermission");
                if (Dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt1.Rows.Count; i++)
                    {
                        TxtDesignationCode.Text = Dt1.Rows[i]["DesignationCode"].ToString();
                        TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);
                        if (Dt1.Rows[i]["LastPermissionDate"].ToString() == "")
                        {
                            TxtLastPermissionDate.Text = "";
                        }
                        else
                        {
                            TxtLastPermissionDate.Text = Convert.ToDateTime(Dt1.Rows[i]["LastPermissionDate"].ToString()).ToString("dd/MM/yyyy");
                        }
                        TxtFromTime.Text = Dt1.Rows[i]["FromTime"].ToString();
                        TxtToTime.Text = Dt1.Rows[i]["ToTime"].ToString();
                        TxtTotHours.Text = Dt1.Rows[i]["TotalHours"].ToString();
                        richTxtDescription.Text = Dt1.Rows[i]["Reason"].ToString();
                        CmbType.Text = Dt1.Rows[i]["PermissionType"].ToString();
                    }
                }
                data = "1";
            }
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

        private void FrmPermissionApproval_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("HR", "Permission Approval");
                SW.SWFormColor(this);
                StrAction = "Save";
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
                InsertPermissionApproval(StrFlagtype);
            }           
        }

        private void InsertPermissionApproval(String Type)
        {
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_PermissionApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }
            DataTable dt = new DataTable();

            Double TotalHours = 0.00;

            String[] StrTotalHours = TxtTotHours.Text.Split(':');
            TotalHours = Convert.ToDouble(StrTotalHours[0]) + Math.Round(Convert.ToDouble(StrTotalHours[1]) / 60, 2);

            if (TotalHours < 0)
            {
                MessageBox.Show("Enter Valid Time HH:MM(24 Hrs. Format)", CompanyName);
                TxtToTime.Focus();
                return;
            }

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

          /*  if (MdlAuto.StrApprovalStage == "1st Level")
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
                FirstLevelApprovedName = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedName = MdlAuto.StrUserName;
                ThirdLevelApprovedName = "";
                FirstLevelApprovalRemarks = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovalRemarks = txtRemark2.Text;
                ThirdLevelApprovalRemarks = "";
                FirstLevelApprovedDate = SW.SWGetTblFld("FirstLevelAppeovedDate", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text, "FirstLevelApprovalFlag", "1", "", "");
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
                FirstLevelApprovedName = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedName = SW.SWGetTblFld("SecondLevelApprovedBy", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovedName = MdlAuto.StrUserName;
                FirstLevelApprovedDate = SW.SWGetTblFld("FirstLevelAppeovedDate", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedDate = SW.SWGetTblFld("SecondLevelApprovedDate", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                FirstLevelApprovalRemarks = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovalRemarks = SW.SWGetTblFld("SecondLevelApprovalRemarks", "Tbl_PermissionApproval", "RequestNo", TxtRequestNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovalRemarks = "";
            }*/
            FirstLevelApprovedName = txtApproved1.Text;
            dt = BL.PermissionApproval(TxtEntryNo.Text + '/' + TxtAccountYear1.Text, TxtEntryDate.Text, TxtEntryNo.Text, TxtAccountYear1.Text,
                TxtRequestNo.Text, TxtRequestDate.Text, TxtEmployeeCode.Text, TxtDesignationCode.Text,TxtLastPermissionDate.Text,TxtFromTime.Text,
                TxtToTime.Text,TxtTotHours.Text, richTxtDescription.Text, FirstLevelFlag, FirstLevelApprovedName, FirstLevelApprovedDate, 
                FirstLevelApprovalRemarks, SecondLevelFlag, SecondLevelApprovedName, SecondLevelApprovedDate, SecondLevelApprovalRemarks, 
                ThirdLevelFlag, ThirdLevelApprovedName, ThirdLevelApprovedDate, ThirdLevelApprovalRemarks, Status, txtRemark.Text,
                MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), Type, TotalHours, CmbType.Text);
            StrErrorResult = BL.checkErrorinDatatable(dt);

            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Permission Approval");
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
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "PermissionRequestNo":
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
                TxtRequestNo.Text = FrmView.listvar;
                TxtRequestDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = FrmView.ListSubVar1;
                TxtEmployeeName.Text = FrmView.ListSubVar2;
                     DataTable Dt1 = new DataTable();
                     Dt1 = BL.SelectLeaveApproval(TxtRequestNo.Text, "SelectPermission");
                     if (Dt1.Rows.Count > 0)
                     {
                         for (int i = 0; i < Dt1.Rows.Count; i++)
                         {
                             TxtDesignationCode.Text = Dt1.Rows[i]["DesignationCode"].ToString(); 
                             TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);
                             if ( Dt1.Rows[i]["LastPermissionDate"].ToString()== "")
                             {
                                 TxtLastPermissionDate.Text = "";
                             }
                             else
                             {
                                 TxtLastPermissionDate.Text = Convert.ToDateTime(Dt1.Rows[i]["LastPermissionDate"].ToString()).ToString("dd/MM/yyyy");
                             }
                             TxtFromTime.Text =  Dt1.Rows[i]["FromTime"].ToString();
                             TxtToTime.Text = Dt1.Rows[i]["ToTime"].ToString();
                             TxtTotHours.Text = Dt1.Rows[i]["TotalHours"].ToString();
                             richTxtDescription.Text = Dt1.Rows[i]["Reason"].ToString();
                             CmbType.Text = Dt1.Rows[i]["PermissionType"].ToString(); 
                         }
                     }
                    break;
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
                TxtRequestDate.Text = Convert.ToDateTime(SW.SWGet_Name("RequestDate", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);
                if (SW.SWGet_Name("LastPermissionDate", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo) == "")
                {
                    TxtLastPermissionDate.Text = "";
                }
                else
                {
                    TxtLastPermissionDate.Text = Convert.ToDateTime(SW.SWGet_Name("LastPermissionDate", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                }
                TxtFromTime.Text = SW.SWGet_Name("FromTime", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                TxtToTime.Text = SW.SWGet_Name("ToTime", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                TxtTotHours.Text = SW.SWGet_Name("TotalHours", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                richTxtDescription.Text = SW.SWGet_Name("Reason", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                CmbType.Text = SW.SWGet_Name("PermissionType", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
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
                TxtRequestDate.Text = Convert.ToDateTime(SW.SWGet_Name("RequestDate", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);
                if (SW.SWGet_Name("LastPermissionDate", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo) == "")
                {
                    TxtLastPermissionDate.Text = "";
                }
                else
                {
                    TxtLastPermissionDate.Text = Convert.ToDateTime(SW.SWGet_Name("LastPermissionDate", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                }
                TxtFromTime.Text = SW.SWGetTblFld("FromTime", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                TxtToTime.Text = SW.SWGetTblFld("ToTime", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                TxtTotHours.Text = SW.SWGetTblFld("TotalHours", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                richTxtDescription.Text = SW.SWGet_Name("Reason", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                String Approved1 = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                CmbType.Text = SW.SWGetTblFld("PermissionType", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "FirstLevelApprovalFlag", "1", "", "");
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
                TxtRequestDate.Text = Convert.ToDateTime(SW.SWGet_Name("RequestDate", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);

                TxtDesignationCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                TxtDesignation.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);
                if (SW.SWGet_Name("LastPermissionDate", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo) == "")
                {
                    TxtLastPermissionDate.Text = "";
                }
                else
                {
                    TxtLastPermissionDate.Text = Convert.ToDateTime(SW.SWGet_Name("LastPermissionDate", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                }
                TxtFromTime.Text = SW.SWGetTblFld("FromTime", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                TxtToTime.Text = SW.SWGetTblFld("ToTime", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                TxtTotHours.Text = SW.SWGetTblFld("TotalHours", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                richTxtDescription.Text = SW.SWGet_Name("Reason", "Tbl_PermissionRequest", "RequestNo", MdlAuto.StrRequestNo);
                String Approved1 = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                String Approved2 = SW.SWGetTblFld("SecondLevelApprovedBy", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                String EmployeeCode2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved2);
                txtApproved2.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode2);
                txtRemark2.Text = SW.SWGetTblFld("SecondLevelApprovalRemarks", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                CmbType.Text = SW.SWGetTblFld("PermissionType", "Tbl_PermissionApproval", "RequestNo", MdlAuto.StrRequestNo, "SecondLevelApprovalFlag", "1", "", "");
            }            
        }
        private void CodeGen()
        {
            IntIncNo = SW.SWGetMaxCode("Tbl_PermissionApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtEntryNo.Text= Convert.ToString(String.Format("{0:D5}", IntIncNo));
            TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear1.Text = MdlAuto.StrAccYear;    
        }

        private void FrmPermissionApproval_KeyPress(object sender, KeyPressEventArgs e)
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

         private void FrmPermissionApproval_FormClosing(object sender, FormClosingEventArgs e)
         {
             try
             {
                 if (e.CloseReason == CloseReason.TaskManagerClosing)
                 {
                     SW.SetFunctionalrights("HR", "Permission Approval");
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
                     SW.SetFunctionalrights("HR", "Permission Approval");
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

         private void TxtFromTime_KeyPress(object sender, KeyPressEventArgs e)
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
                         SW.SWTime(keyascii, TxtFromTime);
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

         private void TxtToTime_KeyPress(object sender, KeyPressEventArgs e)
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
                         SW.SWTime(keyascii, TxtToTime);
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

         private void TxtFromTime_Validated(object sender, EventArgs e)
         {
             try
             {
                 if (TxtFromTime.Text != "")
                 {
                     if (TxtFromTime.Text.Length == 5)
                     {
                         if (TxtToTime.Text != "")
                         {
                             DateTime DT1 = Convert.ToDateTime("01/01/2013 " + TxtFromTime.Text);
                             DateTime DT2 = Convert.ToDateTime("01/01/2013 " + TxtToTime.Text);
                             TimeSpan TS = DT2 - DT1;
                             TxtTotHours.Text = TS.ToString().Substring(0, 5);
                             if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 1 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                             {
                                 MessageBox.Show("Maximum 2 Hrs permission allowed per Request", CompanyName);
                                 TxtToTime.Clear();
                                 TxtTotHours.Clear();
                                 TxtToTime.Focus();
                             }
                             else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 2)
                             {
                                 MessageBox.Show("Maximum 2 Hrs permission allowed per Request", CompanyName);
                                 TxtToTime.Clear();
                                 TxtTotHours.Clear();
                                 TxtToTime.Focus();
                             }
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
                         }
                     }
                     else
                     {
                         MessageBox.Show("Enter Valid Time", CompanyName);
                         TxtTotHours.Clear();
                         TxtFromTime.Clear();
                         TxtFromTime.Focus();
                     }
                 }
                 else
                 {
                     TxtTotHours.Clear();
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

         private void TxtToTime_Validated(object sender, EventArgs e)
         {
             try
             {
                 if (TxtFromTime.Text != "")
                 {
                     if (TxtToTime.Text != "")
                     {
                         if (TxtToTime.Text.Length == 5)
                         {
                             DateTime DT1 = Convert.ToDateTime("01/01/2013 " + TxtFromTime.Text);
                             DateTime DT2 = Convert.ToDateTime("01/01/2013 " + TxtToTime.Text);
                             TimeSpan TS = DT2 - DT1;
                             TxtTotHours.Text = TS.ToString().Substring(0, 5);
                             if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 1 && Convert.ToDouble(TxtTotHours.Text.Substring(3, 2)) > 0)
                             {
                                 MessageBox.Show("Maximum 2 Hrs permission allowed per Request", CompanyName);
                                 TxtToTime.Clear();
                                 TxtTotHours.Clear();
                                 TxtToTime.Focus();
                             }
                             else if (Convert.ToDouble(TxtTotHours.Text.Substring(0, 2)) > 2)
                             {
                                 MessageBox.Show("Maximum 2 Hrs permission allowed per Request", CompanyName);
                                 TxtToTime.Clear();
                                 TxtTotHours.Clear();
                                 TxtToTime.Focus();
                             }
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
                         }
                         else
                         {
                             MessageBox.Show("Enter Valid Time", CompanyName);
                             TxtTotHours.Clear();
                             TxtToTime.Clear();
                             TxtToTime.Focus();
                         }
                     }
                 }
                 else
                 {
                     TxtTotHours.Clear();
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
                     if (CmbType.Text == "Official" && CmbStatus.Text=="Approved")
                     {
                         if (MessageBox.Show("Do you want to Approve the Official Permission?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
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

         private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
         {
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
             //{
             //    if (TxtFromTime.Text != "" && TxtToTime.Text != "")
             //    {
             //        DateTime DT1 = Convert.ToDateTime("01/01/2013 " + TxtFromTime.Text);
             //        DateTime DT2 = Convert.ToDateTime("01/01/2013 " + TxtToTime.Text);
             //        TimeSpan TS = DT2 - DT1;
             //        TxtTotHours.Text = TS.ToString().Substring(0, 5);
             //    }
             //}
         }
         public void Callsearch(string _strOpt)
         {
             switch (_strOpt)
             {
                 case "PermissionRequestNo":

                    // SW.SWComSearch("Select RequestNo,RequestDate,a.EmployeeCode,b.EmployeeName from PermissionApprovalPending a,tbl_Employeemaster b Where a.EmployeeCode=b.EmployeeCode and ReportTo='" + MdlAuto.StrLoginEmployeeCode + "' ", "PermissionRequestNo", "RequestNo", "RequestDate", this, "where", "Request No", "Request Date", "Desc", "a.EmployeeCode", "Employee Code", "b.EmployeeName", "Employee Name", "", "", "", "", "", "", "", 0, "");

                    SW.SWComSearch("Select RequestNo,RequestDate,b.SwapCardNo,b.EmployeeName from PermissionApprovalPending a,tbl_Employeemaster b Where a.EmployeeCode=b.SwapCardNo and ReportTo='" + MdlAuto.StrLoginEmployeeCode + "' ", "PermissionRequestNo", "RequestNo", "RequestDate", this, "where", "Request No", "Request Date", "Desc", "b.SwapCardNo", "Employee Code", "b.EmployeeName", "Employee Name", "", "", "", "", "", "", "", 0, "");
                    // SW.SWComSearch("Select RequestNo,RequestDate,b.SwapCardNo,b.EmployeeName from PermissionApprovalPending a,tbl_Employeemaster b Where a.EmployeeCode=b.SwapCardNo", "PermissionRequestNo", "RequestNo", "RequestDate", this, "where", "Request No", "Request Date", "Desc", "b.SwapCardNo", "Employee Code", "b.EmployeeName", "Employee Name", "", "", "", "", "", "", "", 0, "");

                     break;
             }
         }
         private void TxtRequestNo_DoubleClick(object sender, EventArgs e)
         {
             try
             {

                 Callsearch("PermissionRequestNo");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionRequestApprovalEmp");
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

         private void TxtRequestNo_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {


                 if (e.KeyCode != Keys.Escape)
                 {
                     int keyCode = (int)Keys.F1;
                     if ((int)e.KeyCode == keyCode)
                     {
                         Callsearch("PermissionRequestNo");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionRequestApprovalEmp");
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

         private void TxtRequestNo_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {


                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("PermissionRequestNo");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PermissionRequestApprovalEmp");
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
    }
}
