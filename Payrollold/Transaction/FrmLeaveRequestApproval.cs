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
    public partial class FrmLeaveRequestApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String data1 = "0"; 

        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;
        DataTable dt = new DataTable();
    
        SqlConnection con;

        public FrmLeaveRequestApproval(string LeaverequestNo = "")
        {
            InitializeComponent();
            if (!String.IsNullOrEmpty(LeaverequestNo))
            {
                data1 = "1";
                TxtLeaveReqNo.Text = LeaverequestNo;
                txtRemark1.Focus();
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                String EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                txtApproved1.Text = EmployeeName;
                txtApproved1.Visible = true;
                LblApprovedBy1.Visible = true;
                txtRemark1.Visible = true;
                LblRemarksReason1.Visible = true;
                string date = Convert.ToDateTime(SW.SWGet_Name("LeaveRequestDate", "viwleaveReqApprovalCout", "LeaveRequestNo", TxtLeaveReqNo.Text)).ToString("dd/MM/yyyy");
                TxtLeaveReqDate.Text = date;
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "viwleaveReqApprovalCout", "LeaveRequestNo", TxtLeaveReqNo.Text);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "viwleaveReqApprovalCout", "LeaveRequestNo", TxtLeaveReqNo.Text);
                DataTable Dt1 = new DataTable();
                Dt1 = BL.SelectLeaveApproval(TxtLeaveReqNo.Text, "SelectHD");
                if (Dt1.Rows.Count > 0)
                {

                    for (int i = 0; i < Dt1.Rows.Count; i++)
                    {

                        TXtNoofDay.Text = Dt1.Rows[i]["NoofDays"].ToString();
                        CmbLeaveType.Text = Dt1.Rows[i]["LeaveType"].ToString();
                        TxtBalanceLeave.Text = Dt1.Rows[i]["BalanceLeave"].ToString();
                        TxtLeaveFrom.Text = Convert.ToDateTime(Dt1.Rows[i]["LeaveFrom"]).ToString("dd/MM/yyyy");
                        TxtLeaveTo.Text = Convert.ToDateTime(Dt1.Rows[i]["LeaveTo"]).ToString("dd/MM/yyyy");
                        TxtSubject.Text = Dt1.Rows[i]["Subject"].ToString();
                        TxtCl.Text = Dt1.Rows[i]["CL"].ToString();
                        TxtSl.Text = Dt1.Rows[i]["SL"].ToString();
                        TxtEl.Text = Dt1.Rows[i]["EL"].ToString();
                        TxtCo.Text = Dt1.Rows[i]["CO"].ToString();
                        cmbmonth.Text = Dt1.Rows[i]["MonthNo"].ToString();
                        Txtyear.Text = Dt1.Rows[i]["MonYear"].ToString();
                        richTxtDescription.Text = Dt1.Rows[i]["Description"].ToString();


                        if (Dt1.Rows[i]["SpecialLeave"].ToString() == "1")
                        {
                            ChkSpecialLeave.Checked = true;
                        }
                        else
                        {
                            ChkSpecialLeave.Checked = false;
                        }
                        if (Dt1.Rows[i]["AdvanceLeave"].ToString() == "1")
                        {
                            ChkAdvanceLeave.Checked = true;
                        }
                        else
                        {
                            ChkAdvanceLeave.Checked = false;
                        }
                        CmbNoonType.Text = SW.SWGet_Name("NoonType", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
                        CmbNoonTypeTo.Text = SW.SWGet_Name("NoonTypeTo", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
                    }
              

                }
                dt = BL.SelectLeaveApproval(TxtLeaveReqNo.Text, "SelectDate");
                if (dt.Rows.Count > 0)
                {
                    GrdBWDates.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdBWDates.Rows.Add();
                        GrdBWDates.Rows[i].Cells[0].Value = Convert.ToDateTime(dt.Rows[i]["Date"]).ToString("dd/MM/yyyy");
                        GrdBWDates.Rows[i].Cells[1].Value = dt.Rows[i]["TypeOfLeave"].ToString();
                        GrdBWDates.Rows[i].Cells[2].Value = dt.Rows[i]["leavebalance"].ToString();
                        GrdBWDates.Rows[i].Cells[3].Value = dt.Rows[i]["NoonType"].ToString();
                        GrdBWDates.Rows[i].Cells[5].Value = dt.Rows[i]["LeaveFormat"].ToString();
                    }
                }
   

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

        private void FrmLeaveRequestApproval_Load(object sender, EventArgs e)    
                                
        {
                 try
            {
                SW.SetFunctionalrights("HR", "Leave Request Approval");
                SW.SWFormColor(this);
                StrAction = "Save";
                SW.SWRowHeaderNo(GrdBWDates);
                SW.SWGridColor(GrdBWDates);
                //SW.SWFormButtonStatus(this, "Save");
                CodeGen();
               // FillApproval();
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
                InsertLeaveRequestApproval(StrFlagtype);
            }
           
        }
        private void InsertLeaveRequestApproval(String Type)
        {
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_LeaveRequestApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }
         
            DataTable dt = new DataTable();
            int FirstLevelFlag = 0;
            int SecondLevelFlag = 0;
            int ThirdLevelFlag = 0;
            String FirstLevelApprovedName = "", SecondLevelApprovedName = "", ThirdLevelApprovedName = "";
            String FirstLevelApprovedDate = "", SecondLevelApprovedDate = "", ThirdLevelApprovedDate = "";
            String FirstLevelApprovalRemarks = "",SecondLevelApprovalRemarks = "", ThirdLevelApprovalRemarks = "";
            String Status="";
         /*   if (MdlAuto.StrApprovalStage == "1st Level")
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
                FirstLevelApprovedName = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text, "FirstLevelApprovalFlag","1","","");
                SecondLevelApprovedName = MdlAuto.StrUserName;
                ThirdLevelApprovedName = "";
                FirstLevelApprovalRemarks = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovalRemarks = txtRemark2.Text;
                ThirdLevelApprovalRemarks = "";
                FirstLevelApprovedDate = SW.SWGetTblFld("FirstLevelAppeovedDate", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text, "FirstLevelApprovalFlag", "1", "", "");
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
                FirstLevelApprovedName = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedName = SW.SWGetTblFld("SecondLevelApprovedBy", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovedName = MdlAuto.StrUserName;
                FirstLevelApprovedDate = SW.SWGetTblFld("FirstLevelAppeovedDate", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovedDate = SW.SWGetTblFld("SecondLevelApprovedDate", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovedDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                FirstLevelApprovalRemarks = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text, "FirstLevelApprovalFlag", "1", "", "");
                SecondLevelApprovalRemarks = SW.SWGetTblFld("SecondLevelApprovalRemarks", "Tbl_LeaveRequestApproval", "LeaveRequestNo", TxtLeaveReqNo.Text, "SecondLevelApprovalFlag", "1", "", "");
                ThirdLevelApprovalRemarks = "";
            }*/
            FirstLevelApprovedName = txtApproved1.Text;
            String SpecialLeave = "0", AdvanceLeave = "0";
            if (ChkSpecialLeave.Checked == true)
            {
                SpecialLeave = "1";
            }
            else
            {
                SpecialLeave = "0";
            }
            if (ChkAdvanceLeave.Checked == true)
            {
                AdvanceLeave = "1";
            }
            else
            {
                AdvanceLeave = "0";
            }
            int month = 0;
            month = cmbmonth.SelectedIndex + 1;

            DataRow drow = null;
            DataTable DataAllocate = new DataTable();
            DataTable data = new DataTable();

            data.Columns.Add(new DataColumn("LeaveRequestNo", typeof(string)));
            data.Columns.Add(new DataColumn("NoonType", typeof(string)));
            data.Columns.Add(new DataColumn("WorkedTime", typeof(string)));
            data.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            data.Columns.Add(new DataColumn("Date", typeof(string)));
            data.Columns.Add(new DataColumn("TypeOfLeave", typeof(string)));
            data.Columns.Add(new DataColumn("leavebalance", typeof(string)));
            data.Columns.Add(new DataColumn("Ifhalfday", typeof(string)));
            data.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 0; i < GrdBWDates.Rows.Count - 1; i++)
            {
            

                if (Convert.ToString(GrdBWDates.Rows[i].Cells[1].Value).ToString() == "CASUAL LEAVE")
                {
                    GrdBWDates.Rows[i].Cells[1].Value = "CL";
                }
                if (Convert.ToString(GrdBWDates.Rows[i].Cells[1].Value) == "SICK LEAVE")
                {
                    GrdBWDates.Rows[i].Cells[1].Value = "SL";
                }
                if (Convert.ToString(GrdBWDates.Rows[i].Cells[1].Value) == "EARNED LEAVE")
                {
                    GrdBWDates.Rows[i].Cells[1].Value = "EL";
                }
                drow = data.NewRow();
                drow["LeaveRequestNo"] = TxtLeaveReqNo.Text;
                drow["Date"] = GrdBWDates.Rows[i].Cells[0].Value;
                drow["NoonType"] = Convert.ToString(GrdBWDates.Rows[i].Cells[3].Value);
                //string Work;
                if (Convert.ToString(GrdBWDates.Rows[i].Cells[5].Value) != "Half Time")//"FN" && Convert.ToString(GrdBWDates.Rows[i].Cells[3].Value) == "AN")
                {
                    drow["WorkedTime"] = "Half Time";
                    drow["Ifhalfday"] =Convert.ToString(GrdBWDates.Rows[i].Cells[1].Value);
                }
                else
                {
                    drow["Ifhalfday"] = "";
                    drow["WorkedTime"] = "Full Time";
                }


                drow["WorkedTime"] = Convert.ToString(GrdBWDates.Rows[i].Cells[5].Value);
                drow["EmployeeCode"] = TxtEmployeeCode.Text;
                drow["TypeOfLeave"] = GrdBWDates.Rows[i].Cells[1].Value;
                drow["leavebalance"] = GrdBWDates.Rows[i].Cells[2].Value;
                drow["SINO"] = i + 1;
                data.Rows.Add(drow);
                DataAllocate = data;
            }


            dt = BL.LeaveRequestApproval(TxtEntryNo.Text + '/' + TxtAccountYear.Text, TxtEntryDate.Text, TxtEntryNo.Text, TxtAccountYear.Text,
                TxtLeaveReqNo.Text, TxtLeaveReqDate.Text, TxtEmployeeCode.Text, CmbLeaveType.Text, TxtBalanceLeave.Text, TxtLeaveFrom.Text,
                TxtLeaveTo.Text, TxtSubject.Text, richTxtDescription.Text, txtLastleaveTaken.Text, txtLastleavetype.Text, FirstLevelFlag,
                FirstLevelApprovedName, FirstLevelApprovedDate, FirstLevelApprovalRemarks, SecondLevelFlag, SecondLevelApprovedName,
                SecondLevelApprovedDate, SecondLevelApprovalRemarks, ThirdLevelFlag, ThirdLevelApprovedName, ThirdLevelApprovedDate,
                ThirdLevelApprovalRemarks, Status, txtRemark.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"),
                Type, TXtNoofDay.Text, TxtApprovedDays.Text, CmbNoonType.Text, cmboptionalleave.Text, CmbNoonTypeTo.Text, SpecialLeave, AdvanceLeave,
                TxtCl.Text, TxtSl.Text, TxtEl.Text, TxtCo.Text, month, Txtyear.Text, DataAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);

            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SetFunctionalrights("HR", "Leave Request Approval");
                //SW.SWFormButtonStatus(this, "Save");
                CmbLeaveType.SelectedIndex = -1;
                CmbStatus.SelectedIndex = -1;
                CodeGen();
                GrdBWDates.Rows.Clear();
               // this.Close();
            }
            if (data1 == "1")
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
        //public void call()
        //{
        //    StrAction = "Approve";
        //    BtnSubmit.Text = "&Approve";
        //}
        private void FillApproval()        
        
        {
            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            String EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
            String LastleaveDate = "";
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
                TxtLeaveReqNo.Text = MdlAuto.StrLeaveRequestNo;
                TxtLeaveReqDate.Text = Convert.ToDateTime(SW.SWGet_Name("LeaveRequestDate", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo)).ToString("dd/MM/yyyy");
                TXtNoofDay.Text = SW.SWGet_Name("NoofDays", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                CmbLeaveType.Text = SW.SWGet_Name("LeaveType", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtBalanceLeave.Text = SW.SWGet_Name("BalanceLeave", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtLeaveFrom.Text = Convert.ToDateTime(SW.SWGet_Name("LeaveFrom", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo)).ToString("dd/MM/yyyy");
                TxtLeaveTo.Text = Convert.ToDateTime(SW.SWGet_Name("LeaveTo", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo)).ToString("dd/MM/yyyy");
                TxtSubject.Text = SW.SWGet_Name("Subject", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtCl.Text = SW.SWGet_Name("CL", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtSl.Text = SW.SWGet_Name("SL", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtEl.Text = SW.SWGet_Name("EL", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtCo.Text = SW.SWGet_Name("CO", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                cmbmonth.Text = SW.SWGet_Name("MonthNo", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                Txtyear.Text = SW.SWGet_Name("MonYear", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                richTxtDescription.Text = SW.SWGet_Name("Description", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                if (SW.SWGet_Name("SpecialLeave", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo) == "1")
                {
                    ChkSpecialLeave.Checked = true;
                }
                else
                {
                    ChkSpecialLeave.Checked = false;
                }
                if (SW.SWGet_Name("AdvanceLeave", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo) == "1")
                {
                    ChkAdvanceLeave.Checked = true;
                }
                else
                {
                    ChkAdvanceLeave.Checked = false;
                }
                String StrSql = "", Date = "";
                con = SW.SwotConnection();
                con.Open();
                string qry1 = "USPI_ADDLeaveDays '" + TxtAccountYear.Text + "'";
                SqlCommand cmd = new SqlCommand(qry1, con);
                cmd.ExecuteNonQuery();
                con.Close();
                con = SW.SwotConnection();
                con.Open();
                StrSql = "select MAX(AttendanceDate) PDate from Tbl_Attendance where EmployeeCode='"+TxtEmployeeCode.Text+"' and AttendanceDate<'"+Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MMM/yyyy")+"' and AttendanceStatus='Absent'and AttendanceDate not in (select HolidayDate from Tbl_HoildayDatesLeave)";
                cmd = new SqlCommand(StrSql, con);
                SqlDataReader TheReader = cmd.ExecuteReader();
                if (TheReader.HasRows)
                {
                    while (TheReader.Read())
                    {
                        Date = TheReader["PDate"].ToString();
                    }
                }
                TheReader.Close();
                con.Close();
                if (Date != "")
                {
                    LastleaveDate = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                }
                if (LastleaveDate != "" && LastleaveDate != "0" && LastleaveDate != "1900-01-01")
                {
                    txtLastleaveTaken.Text = Convert.ToDateTime(LastleaveDate).ToString("dd/MM/yyyy");
                    String LastLeaveType = SW.SWGetTblFld("LeaveType", "Tbl_LeaveRequest", "EmployeeCode", TxtEmployeeCode.Text, "Leaveto", Convert.ToDateTime(LastleaveDate).ToString("dd/MMM/yyyy"), "", "");
                    txtLastleavetype.Text = LastLeaveType;
                }
                else
                {
                    txtLastleavetype.Text = "";
                }
                if (CmbLeaveType.Text == "Optional Leave")
                {
                    cmboptionalleave.Visible = true;
                    cmboptionalleave.Text = Convert.ToDateTime(SW.SWGet_Name("OptionalLeaveDate", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo)).ToString("dd/MM/yyyy");
                }
                else
                {
                    cmboptionalleave.Visible = false;
                    cmboptionalleave.SelectedIndex = -1;
                }
                CmbNoonType.Text = SW.SWGet_Name("NoonType", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
                CmbNoonTypeTo.Text = SW.SWGet_Name("NoonTypeTo", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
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
                TxtLeaveReqNo.Text = MdlAuto.StrLeaveRequestNo;
                TxtLeaveReqDate.Text = Convert.ToDateTime(SW.SWGet_Name("LeaveRequestDate", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo)).ToString("dd/MM/yyyy");
                TXtNoofDay.Text = SW.SWGet_Name("NoofDays", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                CmbLeaveType.Text = SW.SWGetTblFld("LeaveType", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                TxtBalanceLeave.Text = SW.SWGet_Name("BalanceLeave", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtLeaveFrom.Text = Convert.ToDateTime(SW.SWGetTblFld("LeaveFrom", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "FirstLevelApprovalFlag", "1", "", "")).ToString("dd/MM/yyyy");
                TxtLeaveTo.Text = Convert.ToDateTime(SW.SWGetTblFld("LeaveTo", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "FirstLevelApprovalFlag", "1", "", "")).ToString("dd/MM/yyyy");
                TxtSubject.Text = SW.SWGetTblFld("Subject", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                richTxtDescription.Text = SW.SWGetTblFld("Description", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                if (SW.SWGet_Name("SpecialLeave", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo) == "1")
                {
                    ChkSpecialLeave.Checked = true;
                }
                else
                {
                    ChkSpecialLeave.Checked = false;
                }
                if (SW.SWGet_Name("AdvanceLeave", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo) == "1")
                {
                    ChkAdvanceLeave.Checked = true;
                }
                else
                {
                    ChkAdvanceLeave.Checked = false;
                }
                String StrSql = "", Date = "";
                con = SW.SwotConnection();
                con.Open();
                string qry1 = "USPI_ADDLeaveDays '" + TxtAccountYear.Text + "'";
                SqlCommand cmd = new SqlCommand(qry1, con);
                cmd.ExecuteNonQuery();
                con.Close();
                con = SW.SwotConnection();
                con.Open();
                StrSql = "select MAX(AttendanceDate) PDate from Tbl_Attendance where EmployeeCode='" + TxtEmployeeCode.Text + "' and AttendanceDate<'" + Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MMM/yyyy") + "' and AttendanceStatus='Absent'and AttendanceDate not in (select HolidayDate from Tbl_HoildayDatesLeave)";
                cmd = new SqlCommand(StrSql, con);
                SqlDataReader TheReader = cmd.ExecuteReader();
                if (TheReader.HasRows)
                {
                    while (TheReader.Read())
                    {
                        Date = TheReader["PDate"].ToString();
                    }
                }
                TheReader.Close();
                con.Close();
                if (Date != "")
                {
                    LastleaveDate = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                }
                if (LastleaveDate != "" && LastleaveDate != "0" && LastleaveDate != "1900-01-01")
                {
                    txtLastleaveTaken.Text = Convert.ToDateTime(LastleaveDate).ToString("dd/MM/yyyy");
                    String LastLeaveType = SW.SWGetTblFld("LeaveType", "Tbl_LeaveRequest", "EmployeeCode", TxtEmployeeCode.Text, "Leaveto", Convert.ToDateTime(LastleaveDate).ToString("dd/MMM/yyyy"), "", "");
                    txtLastleavetype.Text = LastLeaveType;
                }
                else
                {
                    txtLastleavetype.Text = "";
                }
                String Approved1 = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                if (CmbLeaveType.Text == "Optional Leave")
                {
                    cmboptionalleave.Visible = true;
                    cmboptionalleave.Text = SW.SWGet_Name("OptionalLeaveDate", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
                }
                else
                {
                    cmboptionalleave.Visible = false;
                    cmboptionalleave.SelectedIndex = -1;
                }
                CmbNoonType.Text = SW.SWGet_Name("NoonType", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
                CmbNoonTypeTo.Text = SW.SWGet_Name("NoonTypeTo", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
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
                TxtLeaveReqNo.Text = MdlAuto.StrLeaveRequestNo;
                TxtLeaveReqDate.Text = Convert.ToDateTime(SW.SWGet_Name("LeaveRequestDate", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo)).ToString("dd/MM/yyyy");
                TXtNoofDay.Text = SW.SWGet_Name("NoofDays", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                CmbLeaveType.Text = SW.SWGetTblFld("LeaveType", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                TxtBalanceLeave.Text = SW.SWGet_Name("BalanceLeave", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo);
                TxtLeaveFrom.Text = Convert.ToDateTime(SW.SWGetTblFld("LeaveFrom", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "SecondLevelApprovalFlag", "1", "", "")).ToString("dd/MM/yyyy");
                TxtLeaveTo.Text = Convert.ToDateTime(SW.SWGetTblFld("LeaveTo", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "SecondLevelApprovalFlag", "1", "", "")).ToString("dd/MM/yyyy");
                TxtSubject.Text = SW.SWGetTblFld("Subject", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                richTxtDescription.Text = SW.SWGetTblFld("Description", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                if (SW.SWGet_Name("SpecialLeave", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo) == "1")
                {
                    ChkSpecialLeave.Checked = true;
                }
                else
                {
                    ChkSpecialLeave.Checked = false;
                }
                if (SW.SWGet_Name("AdvanceLeave", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo) == "1")
                {
                    ChkAdvanceLeave.Checked = true;
                }
                else
                {
                    ChkAdvanceLeave.Checked = false;
                }
                String StrSql = "", Date = "";
                con = SW.SwotConnection();
                con.Open();
                string qry1 = "USPI_ADDLeaveDays '" + TxtAccountYear.Text + "'";
                SqlCommand cmd = new SqlCommand(qry1, con);
                cmd.ExecuteNonQuery();
                con.Close();
                con = SW.SwotConnection();
                con.Open();
                StrSql = "select MAX(AttendanceDate) PDate from Tbl_Attendance where EmployeeCode='" + TxtEmployeeCode.Text + "' and AttendanceDate<'" + Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MMM/yyyy") + "' and AttendanceStatus='Absent'and AttendanceDate not in (select HolidayDate from Tbl_HoildayDatesLeave)";
                cmd = new SqlCommand(StrSql, con);
                SqlDataReader TheReader = cmd.ExecuteReader();
                if (TheReader.HasRows)
                {
                    while (TheReader.Read())
                    {
                        Date = TheReader["PDate"].ToString();
                    }
                }
                TheReader.Close();
                con.Close();
                if (Date != "")
                {
                    LastleaveDate = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                }
                if (LastleaveDate != "" && LastleaveDate != "0" && LastleaveDate != "1900-01-01")
                {
                    txtLastleaveTaken.Text = Convert.ToDateTime(LastleaveDate).ToString("dd/MM/yyyy");
                    String LastLeaveType = SW.SWGetTblFld("LeaveType", "Tbl_LeaveRequest", "EmployeeCode", TxtEmployeeCode.Text, "Leaveto", Convert.ToDateTime(LastleaveDate).ToString("dd/MMM/yyyy"), "", "");
                    txtLastleavetype.Text = LastLeaveType;
                }
                else
                {
                    txtLastleavetype.Text = "";
                }
                String Approved1 = SW.SWGetTblFld("FirstLevelAppeovedBy", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "FirstLevelApprovalFlag", "1", "", "");
                String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved1);
                txtApproved1.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode1);
                txtRemark1.Text = SW.SWGetTblFld("FirstLevelApprovalRemarks", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                String Approved2 = SW.SWGetTblFld("SecondLevelApprovedBy", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                String EmployeeCode2 = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", Approved2);
                txtApproved2.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode2);
                txtRemark2.Text = SW.SWGetTblFld("SecondLevelApprovalRemarks", "Tbl_LeaveRequestApproval", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo, "SecondLevelApprovalFlag", "1", "", "");
                if (CmbLeaveType.Text == "Optional Leave")
                {
                    cmboptionalleave.Visible = true;
                    cmboptionalleave.Text = SW.SWGet_Name("OptionalLeaveDate", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
                }
                else
                {
                    cmboptionalleave.Visible = false;
                    cmboptionalleave.SelectedIndex = -1;
                }
                CmbNoonType.Text = SW.SWGet_Name("NoonType", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
                CmbNoonTypeTo.Text = SW.SWGet_Name("NoonTypeTo", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
            }
            if (CmbLeaveType.Text == "Annual Leave" || CmbLeaveType.Text == "Medical Leave")
            {
                ChkAdvanceLeave.Enabled = true;
            }
            else
            {
                ChkAdvanceLeave.Enabled = false;
            }

            dt = BL.SelectLeaveApproval(TxtLeaveReqNo.Text, "SelectDate");
            if (dt.Rows.Count > 0)
            {
                GrdBWDates.Rows.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdBWDates.Rows.Add();
                    GrdBWDates.Rows[i].Cells[0].Value = Convert.ToDateTime(dt.Rows[i]["Date"]).ToString("dd/MM/yyyy");
                    GrdBWDates.Rows[i].Cells[1].Value = dt.Rows[i]["TypeOfLeave"].ToString();
                    GrdBWDates.Rows[i].Cells[2].Value = dt.Rows[i]["leavebalance"].ToString();
                    GrdBWDates.Rows[i].Cells[3].Value = dt.Rows[i]["NoonType"].ToString();
                }
            }
        }
        private void CodeGen()
        {
            IntIncNo = SW.SWGetMaxCode("Tbl_LeaveRequestApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtEntryNo.Text= Convert.ToString(String.Format("{0:D5}", IntIncNo));
            TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;    
        }

        private void FrmLeaveRequestApproval_KeyPress(object sender, KeyPressEventArgs e)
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
                 CmbStatus.Text = "Not-Approved";
                 StrAction = "Save";

                 if (SW.ValidateForm(this))
                 {
                     //if (MessageBox.Show("Do you want to Not Approve the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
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

         private void DTP1_ValueChanged(object sender, EventArgs e)
         {
             try
             {
                 TxtLeaveFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                 TxtLeaveTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }

         }

         private void FrmLeaveRequestApproval_FormClosing(object sender, FormClosingEventArgs e)
         {
             try
             {
                 if (e.CloseReason == CloseReason.TaskManagerClosing)
                 {
                     SW.SetFunctionalrights("HR", "Leave Request Approval");
                     con = SW.SwotConnection();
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
                     SW.SetFunctionalrights("HR", "Leave Request Approval");
                     StrAction = "Cancel";
                     //SW.SWFormButtonStatus(this, StrAction);
                     SW.SWCntrlsClear(this);
                     CmbLeaveType.SelectedIndex = -1;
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

         private void TxtLeaveFrom_Enter(object sender, EventArgs e)
         {
             try
             {
                 SW.VisibleF1Hlp(LblS2, LblDate, 0);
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

         private void TxtLeaveFrom_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 int keyascii = 0;
                 keyascii = Convert.ToInt32(e.KeyChar);
                 if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                 {
                     if (SW.SWDateChar(keyascii) != 0)
                     {
                         SW.SWDate(keyascii, TxtLeaveFrom);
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

         private void TxtLeaveFrom_Leave(object sender, EventArgs e)
         {
             try
             {
                 LblDate.Visible = false;
                 if (TxtLeaveFrom.Text != "")
                 {
                     if (TxtLeaveFrom.Text.Length < 10)
                     {
                         SW.IsDate(TxtLeaveFrom.Text);
                         TxtLeaveFrom.Clear();
                         TxtLeaveFrom.Focus();
                     }
                     else
                     {
                         if (TxtLeaveTo.Text != "")
                         {
                             if (SW.EntryDtChkGrt("Leave From", Convert.ToDateTime(TxtLeaveTo.Text), Convert.ToDateTime(TxtLeaveFrom.Text), "Leave To") == false)
                             {
                                 TxtLeaveFrom.Text = "";
                                 TxtLeaveFrom.Focus();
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

         private void DTP1_Validated(object sender, EventArgs e)
         {
             try
             {
                 if (TxtLeaveFrom.Text != "")
                 {
                     if (TxtLeaveTo.Text != "")
                     {
                         if (SW.EntryDtChkGrt("Leave From", Convert.ToDateTime(TxtLeaveTo.Text), Convert.ToDateTime(TxtLeaveFrom.Text), "Leave To") == false)
                         {
                             TxtLeaveFrom.Text = "";
                             TxtLeaveFrom.Focus();
                         }
                     }
                 }
                 if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                 {
                     if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                     {
                         DataTable DtData = new DataTable();
                         DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text,"");
                         if (DtData.Rows.Count > 0)
                         {
                             TxtApprovedDays.Text = DtData.Rows[0][0].ToString();
                         }
                         else
                         {
                             TxtApprovedDays.Text = "0";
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

         private void TxtLeaveTo_Enter(object sender, EventArgs e)
         {
             try
             {
                 SW.VisibleF1Hlp(LblS3, LblDate, 0);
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

         private void TxtLeaveTo_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 int keyascii = 0;
                 keyascii = Convert.ToInt32(e.KeyChar);
                 if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                 {
                     if (SW.SWDateChar(keyascii) != 0)
                     {
                         SW.SWDate(keyascii, TxtLeaveTo);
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

         private void TxtLeaveTo_Leave(object sender, EventArgs e)
         {
             try
             {
                 LblDate.Visible = false;
                 if (TxtLeaveTo.Text != "")
                 {
                     if (TxtLeaveTo.Text.Length < 10)
                     {
                         SW.IsDate(TxtLeaveTo.Text);
                         TxtLeaveTo.Clear();
                         TxtLeaveTo.Focus();
                     }
                     else
                     {
                         if (TxtLeaveFrom.Text != "")
                         {
                             if (SW.EntryDtChk("Leave To", Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), "Leave From") == false)
                             {
                                 TxtLeaveTo.Text = "";
                                 TxtLeaveTo.Focus();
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

         private void DTP2_Validated(object sender, EventArgs e)
         {
             try
             {
                 if (TxtLeaveTo.Text != "")
                 {
                     if (TxtLeaveFrom.Text != "")
                     {
                         if (SW.EntryDtChk("Leave To", Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), "Leave From") == false)
                         {
                             TxtLeaveTo.Text = "";
                             TxtLeaveTo.Focus();
                         }
                     }
                 }
                 if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                 {
                     if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                     {
                         DataTable DtData = new DataTable();
                         DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text,"");
                         if (DtData.Rows.Count > 0)
                         {
                             TxtApprovedDays.Text = DtData.Rows[0][0].ToString();
                         }
                         else
                         {
                             TxtApprovedDays.Text = "0";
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

         private void TxtLeaveFrom_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                 {
                     con.Open();
                     string qry2 = "Select COUNT(*) From Tbl_Attendance Where EmployeeCode='" + TxtEmployeeCode.Text + "' And AttendanceDate>'" + Convert.ToDateTime(TxtLeaveFrom.Text).ToString("dd/MMM/yyyy") + "' And AttendanceStatus='Present'";
                     SqlCommand cmd = new SqlCommand(qry2, con);
                     int _Counts = Convert.ToInt32(cmd.ExecuteScalar());
                     con.Close();
                     Double Count = 0;
                     if (SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request") == "")
                     {
                         Count = 0;
                     }
                     else
                     {
                         Count = Convert.ToDouble(SW.SWGet_Name("Condition", "Tbl_Conditions", "Reason", "Leave Request"));
                     }
                     if (_Counts > Count)
                     {
                         MessageBox.Show("Leave Request for " + TxtLeaveFrom.Text + " should be applied with in " + Count + " working days", CompanyName);
                         TxtLeaveFrom.Clear();
                         TxtLeaveFrom.Focus();
                         return;
                     }
                     if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                     {
                         DataTable DtData = new DataTable();
                         DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text,"");
                         if (DtData.Rows.Count > 0)
                         {
                             TxtApprovedDays.Text = DtData.Rows[0][0].ToString();
                         }
                         else
                         {
                             TxtApprovedDays.Text = "0";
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

         private void TxtLeaveTo_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                 {
                     if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                     {
                         DataTable DtData = new DataTable();
                         DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text,"");
                         if (DtData.Rows.Count > 0)
                         {
                             TxtApprovedDays.Text = DtData.Rows[0][0].ToString();
                         }
                         else
                         {
                             TxtApprovedDays.Text = "0";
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
         public void Callsearch(string _strOpt)
         {
             switch (_strOpt)
             {
                 case "LeaveRequestNo":

                     SW.SWComSearch("Select LeaveRequestNo,LeaveRequestDate,a.EmployeeCode,b.EmployeeName from LeaveApprovalPending a,tbl_Employeemaster b Where a.EmployeeCode=b.EmployeeCode and ReportTo='" +  MdlAuto.StrLoginEmployeeCode + "' ", "LeaveRequestNo", "LeaveRequestNo", "LeaveRequestDate", this, "where", "LeaveRequest No", "LeaveRequest Date", "Desc", "a.EmployeeCode", "Employee Code", "b.EmployeeName", "Employee Name", "", "", "", "", "", "", "", 0, "");

                     break;
             }
         }
         public void ShowRecords(SWOT_MFG.FrmView Frm)
         {
             switch (SWOT_MFG.MdlAuto.Tmpfield)
             {
                 case "LeaveRequestNo":
                     txtRemark1.Focus();
                     String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                       String EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                        txtApproved1.Text = EmployeeName;
                        txtApproved1.Visible = true;
                        LblApprovedBy1.Visible = true;
                        txtRemark1.Visible = true;
                        LblRemarksReason1.Visible = true;
                     TxtLeaveReqNo.Text = FrmView.listvar;
                     TxtLeaveReqDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                     TxtEmployeeCode.Text = FrmView.ListSubVar1;
                     TxtEmployeeName.Text = FrmView.ListSubVar2;
                     DataTable Dt1 = new DataTable();
                     Dt1 = BL.SelectLeaveApproval(TxtLeaveReqNo.Text, "SelectHD");
                     if (Dt1.Rows.Count > 0)
                     {

                         for (int i = 0; i < Dt1.Rows.Count; i++)
                         {

                             TXtNoofDay.Text = Dt1.Rows[i]["NoofDays"].ToString();
                             CmbLeaveType.Text = Dt1.Rows[i]["LeaveType"].ToString();
                             TxtBalanceLeave.Text = Dt1.Rows[i]["BalanceLeave"].ToString();
                             TxtLeaveFrom.Text =Convert.ToDateTime( Dt1.Rows[i]["LeaveFrom"]).ToString("dd/MM/yyyy");
                             TxtLeaveTo.Text = Convert.ToDateTime(Dt1.Rows[i]["LeaveTo"]).ToString("dd/MM/yyyy");
                             TxtSubject.Text = Dt1.Rows[i]["Subject"].ToString();
                             TxtCl.Text = Dt1.Rows[i]["CL"].ToString();
                             TxtSl.Text = Dt1.Rows[i]["SL"].ToString();
                             TxtEl.Text = Dt1.Rows[i]["EL"].ToString();
                             TxtCo.Text = Dt1.Rows[i]["CO"].ToString();
                             cmbmonth.Text = Dt1.Rows[i]["MonthNo"].ToString();
                             Txtyear.Text = Dt1.Rows[i]["MonYear"].ToString();
                             richTxtDescription.Text = Dt1.Rows[i]["Description"].ToString();
                            
                        
                             if ( Dt1.Rows[i]["SpecialLeave"].ToString()  == "1")
                             {
                                 ChkSpecialLeave.Checked = true;
                             }
                             else
                             {
                                 ChkSpecialLeave.Checked = false;
                             }
                             if (Dt1.Rows[i]["AdvanceLeave"].ToString()  == "1")
                             {
                                 ChkAdvanceLeave.Checked = true;
                             }
                             else
                             {
                                 ChkAdvanceLeave.Checked = false;
                             }
                             CmbNoonType.Text = SW.SWGet_Name("NoonType", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
                             CmbNoonTypeTo.Text = SW.SWGet_Name("NoonTypeTo", "Tbl_LeaveRequest", "LeaveRequestNo", MdlAuto.StrLeaveRequestNo).ToString();
                         }
                     }
                     dt = BL.SelectLeaveApproval(TxtLeaveReqNo.Text, "SelectDate");
                     if (dt.Rows.Count > 0)
                     {
                         GrdBWDates.Rows.Clear();
                         for (int i = 0; i < dt.Rows.Count; i++)
                         {
                             GrdBWDates.Rows.Add();
                             GrdBWDates.Rows[i].Cells[0].Value = Convert.ToDateTime(dt.Rows[i]["Date"]).ToString("dd/MM/yyyy");
                             GrdBWDates.Rows[i].Cells[1].Value = dt.Rows[i]["TypeOfLeave"].ToString();
                             GrdBWDates.Rows[i].Cells[2].Value = dt.Rows[i]["leavebalance"].ToString();
                             GrdBWDates.Rows[i].Cells[3].Value = dt.Rows[i]["NoonType"].ToString();
                         }
                     }

                     break;
             }
         }
         private void CmbLeaveType_TextChanged(object sender, EventArgs e)
         {
             //try
             //{
             //    if (CmbLeaveType.Text != "")
             //    {
             //        TxtBalanceLeave.Text = "0";
             //        string format1 = "yyyy-MM-dd HH:mm:ss";
             //        string date1 = TxtLeaveReqDate.Text;
             //        DateTime a1 = Convert.ToDateTime(date1);
             //        string b1 = a1.ToString(format1);
             //        DataTable dt = new DataTable();
             //        cmboptionalleave.Visible = false;
             //        String LeaveType = "";
             //        LeaveType = CmbLeaveType.Text;
             //        con = SW.SwotConnection();
             //        con.Open();
             //        string qry = "USPS_Leavedayscalculation '" + LeaveType + "','" + TxtEmployeeCode.Text + "','" + b1 + "','" + TxtAccountYear.Text + "'";
             //        SqlDataAdapter da = new SqlDataAdapter("USPS_Leavedayscalculation '" + LeaveType + "','" + TxtEmployeeCode.Text + "','" + b1 + "','" + TxtAccountYear.Text + "'", con);
             //        da.Fill(dt);
             //        con.Close();
             //        if (CmbLeaveType.Text != "")
             //        {
             //            DataView dataView = new DataView(dt, "LeaveType='" + LeaveType + "'", "", DataViewRowState.CurrentRows);
             //            if (dataView.Count > 0)
             //            {
             //                //TxtBalanceLeave.Text = dataView[0][9].ToString();
             //            }
             //        }
             //        if (CmbLeaveType.Text == "Optional Leave")
             //        {
             //            cmboptionalleave.Visible = true;
             //            cmboptionalleave.Text = Convert.ToDateTime(SW.SWGet_Name("OptionalLeaveDate", "Tbl_LeaveRequest", "LeaveRequestNo", TxtLeaveReqNo.Text)).ToString("dd/MM/yyyy");
             //        }
             //        else
             //        {
             //            TxtLeaveFrom.Enabled = true;
             //            TxtLeaveTo.Enabled = true;
             //            DTP1.Visible = true;
             //            DTP2.Visible = true;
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

         private void CmbNoonType_SelectedIndexChanged(object sender, EventArgs e)
         {
             try
             {
                 if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                 {
                     if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                     {
                         DataTable DtData = new DataTable();
                         DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text,"");
                         if (DtData.Rows.Count > 0)
                         {
                             TxtApprovedDays.Text = DtData.Rows[0][0].ToString();
                         }
                         else
                         {
                             TxtApprovedDays.Text = "0";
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

         private void CmbNoonTypeTo_SelectedIndexChanged(object sender, EventArgs e)
         {
             try
             {
                 if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                 {
                     if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                     {
                         DataTable DtData = new DataTable();
                         DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text,"");
                         if (DtData.Rows.Count > 0)
                         {
                             TxtApprovedDays.Text = DtData.Rows[0][0].ToString();
                         }
                         else
                         {
                             TxtApprovedDays.Text = "0";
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

         private void CmbNoonType_KeyDown(object sender, KeyEventArgs e)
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

         private void CmbNoonType_KeyPress(object sender, KeyPressEventArgs e)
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

         private void BtnApproved_Click(object sender, EventArgs e)
         {
             try
             {
                CmbStatus.Text = "Approved";
                StrAction = "Save";

                 if (SW.ValidateForm(this))
                 {
                     //if (MessageBox.Show("Do you want to Approve the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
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

         private void ChkSpecialLeave_CheckedChanged(object sender, EventArgs e)
         {
             try
             {
                 if (ChkSpecialLeave.Checked == true)
                 {
                     ChkAdvanceLeave.Checked = false;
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

         private void ChkAdvanceLeave_CheckedChanged(object sender, EventArgs e)
         {
             try
             {
                 if (ChkAdvanceLeave.Checked == true)
                 {
                     ChkSpecialLeave.Checked = false;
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

         private void CmbLeaveType_SelectedIndexChanged(object sender, EventArgs e)
         {
             try
             {
                 if (TxtLeaveFrom.Text != "" && TxtLeaveTo.Text != "")
                 {
                     if (TxtLeaveFrom.Text.Length == 10 && TxtLeaveTo.Text.Length == 10)
                     {
                         DataTable DtData = new DataTable();
                         DtData = BL.SelectNoofDays(Convert.ToDateTime(TxtLeaveFrom.Text), Convert.ToDateTime(TxtLeaveTo.Text), CmbNoonType.Text, CmbNoonTypeTo.Text, CmbLeaveType.Text,"");
                         if (DtData.Rows.Count > 0)
                         {
                             TxtApprovedDays.Text = DtData.Rows[0][0].ToString();
                         }
                         else
                         {
                             TxtApprovedDays.Text = "0";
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

         private void GrdBWDates_CellContentClick(object sender, DataGridViewCellEventArgs e)
         {

         }

         private void GrdBWDates_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
         {
             SW.SWRowHeaderNo(GrdBWDates);
         }

         private void TxtLeaveReqNo_DoubleClick(object sender, EventArgs e)
         {
             try
             {


                 Callsearch("LeaveRequestNo");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestApprovalEmp");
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

         private void TxtLeaveReqNo_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                

                     if (e.KeyCode != Keys.Escape)
                     {
                         int keyCode = (int)Keys.F1;
                         if ((int)e.KeyCode == keyCode)
                         {
                             Callsearch("LeaveRequestNo");
                             SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestApprovalEmp");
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

         private void TxtLeaveReqNo_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 

                     if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                     {
                         Callsearch("LeaveRequestNo");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveRequestApprovalEmp");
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

         private void groupBox1_Enter(object sender, EventArgs e)
         {

         }
    }
}
