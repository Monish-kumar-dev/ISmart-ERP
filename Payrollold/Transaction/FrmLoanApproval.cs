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
    public partial class FrmLoanApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;
        DataTable dt = new DataTable();
        String data = "0";

        public FrmLoanApproval(string LeaverequestNo = "")
        {
            InitializeComponent();
            if (!String.IsNullOrEmpty(LeaverequestNo))
            {
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                String EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
              
                LblApprovedBy1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved.Text = EmployeeName;
                TxtLoanRequestNo.Text = LeaverequestNo;
                TxtLoanRequestDate.Text = Convert.ToDateTime(SW.SWGet_Name("LoanRequestDate", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtLoanAmount.Text = SW.SWGet_Name("LoanAmount", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                numericUpDownMM.Text = SW.SWGet_Name("LoanPeriodMonth", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                numericUpDownMM.Text = SW.SWGet_Name("LoanPeriodYear", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtSubject.Text = SW.SWGet_Name("Subject", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtEffectiveDate.Text = SW.SWGet_Name("Effectivedate", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                richTxtDescription.Text = SW.SWGet_Name("Remarks", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                richTxtDescription.Text = SW.SWGet_Name("Description", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text); 
                numericUpDownMM.Value = Convert.ToDecimal( SW.SWGet_Name("LoanPeriodMonth", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text));
                numericUpDownYY.Value = Convert.ToDecimal(SW.SWGet_Name("LoanPeriodYear", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text));
                TxtPreviousLoanReqNo.Text = SW.SWGet_Name("LoanAmount", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                DataTable dt1 = BL.SelectLoanRequest(TxtEmployeeCode.Text, "", "", "PreviousLoanReq");
                if (dt1.Rows.Count > 0)
                {
                    TxtPreviousLoanReqNo.Text = dt1.Rows[0]["LoanRequestNo"].ToString();
                }
                else
                {
                    TxtPreviousLoanReqNo.Text = "";
                }
                DataTable dt2 = BL.SelectLoanRequest(TxtEmployeeCode.Text, "", "", "Balance");
                if (dt2.Rows.Count > 0)
                {
                    txtbalanceAmount.Text = dt2.Rows[0]["currentbalance"].ToString();
                }
                else
                {
                    txtbalanceAmount.Text = "0";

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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {


                case "LoanRequest":
                    SW.SWComSearch("select LoanRequestNo,LoanRequestDate,EmployeeCode from Tbl_LoanRequest where LoanRequestNo not in(select LoanRequestNo from Tbl_Loanapproval) and AccountYear='" + txtAccyear.Text + "'", "LoanRequest", "LoanRequestNo", "LoanRequestDate", this, "where", "Loan RequestNo", "LoanRequest Date", "Desc", "EmployeeCode", "Employee Code", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ForwardApprove":
                    SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster where EmployeeType<>'CONTRACT'", "ForwardApprove", "EmployeeCode", "EmployeeName", this, "Where", "Employee Code", "EmployeeName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "LoanRequest":

                    TxtLoanRequestNo.Text = FrmView.listvar;
                    TxtLoanRequestDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                    TxtEmployeeCode.Text = FrmView.ListSubVar1;
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                    dt = BL.SelectLoanRequest(TxtLoanRequestNo.Text, "", "", "Select");
                    if (dt.Rows.Count > 0)
                    {
                        if (!String.IsNullOrEmpty(Convert.ToDateTime(dt.Rows[0]["Effectivedate"]).ToString("dd/MM/yyyy")))
                        {
                            TxtEffectiveDate.Text = Convert.ToDateTime(dt.Rows[0]["Effectivedate"]).ToString("dd/MM/yyyy");
                        }

                        TxtLoanAmount.Text = dt.Rows[0]["LoanAmount"].ToString();
                        numericUpDownMM.Value = Convert.ToDecimal(dt.Rows[0]["LoanPeriodMonth"].ToString());
                        numericUpDownYY.Value = Convert.ToDecimal(dt.Rows[0]["LoanPeriodYear"].ToString());
                        TxtSubject.Text = dt.Rows[0]["Subject"].ToString();
                        richTxtDescription.Text = dt.Rows[0]["Description"].ToString();
                    }
                    DataTable dt1 = BL.SelectLoanRequest(TxtEmployeeCode.Text, "", "", "PreviousLoanReq");
                    if (dt1.Rows.Count > 0)
                    {
                        TxtPreviousLoanReqNo.Text = dt1.Rows[0]["LoanRequestNo"].ToString();
                    }
                    else
                    {
                        TxtPreviousLoanReqNo.Text = "";
                    }
                    DataTable dt2 = BL.SelectLoanRequest(TxtEmployeeCode.Text, "", "", "Balance");
                    if (dt2.Rows.Count > 0)
                    {
                        txtbalanceAmount.Text = dt2.Rows[0]["currentbalance"].ToString();
                    }
                    else
                    {
                        txtbalanceAmount.Text = "0";

                    }
                  
                    break;
                case "ForwardApprove":
                    txtForAppCode.Text = FrmView.listvar;
                    txtForappName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void TxtLoanRequestNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("LoanRequest");
            SWOT_MFG.FrmView frmv = new SWOT_MFG.FrmView(this, "LoanApproval");
            frmv.ShowDialog();
        }

        private void TxtLoanRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keycodes = (int)Keys.F1;
                if ((int)e.KeyCode == keycodes)
                {
                    Callsearch("LoanRequest");
                    SWOT_MFG.FrmView frmv = new SWOT_MFG.FrmView(this, "LoanApproval");
                    frmv.ShowDialog();
                    e.Handled = true;
                }
                else
                {
                    e.Handled = true;
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLoanRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("LoanRequest");
                SWOT_MFG.FrmView frmv = new SWOT_MFG.FrmView(this, "LoanApproval");
                frmv.ShowDialog();
            }
        }

        private void FrmLoanApproval_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SetFunctionalrights("HR", "Loan Approval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                txtApproved.Text = MdlAuto.StrUserName;
                txtAppcode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);    
                //txtApproved.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                 CodeGen();
                FillApproval();
                //ActiveLoans();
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
               
                LblApprovedBy1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved.Text = EmployeeName;
                TxtLoanRequestNo.Text = MdlAuto.StrRequestNo;
                TxtLoanRequestDate.Text = Convert.ToDateTime(SW.SWGet_Name("LoanRequestDate", "Tbl_LoanRequest", "LoanRequestNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtLoanAmount.Text = SW.SWGet_Name("LoanAmount", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                numericUpDownMM.Text = SW.SWGet_Name("LoanPeriodMonth", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                numericUpDownMM.Text = SW.SWGet_Name("LoanPeriodYear", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtSubject.Text = SW.SWGet_Name("Subject", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtEffectiveDate.Text = SW.SWGet_Name("Effectivedate", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                richTxtDescription.Text = SW.SWGet_Name("Remarks", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
               TxtPreviousLoanReqNo.Text= SW.SWGet_Name("LoanAmount", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                //TxtLoanRequestNo.Text = StrLeaveRequestNo[0];
                //TxtAccountYear.Text = StrLeaveRequestNo[1];
                //TxtLoanRequestDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["LoanRequestDate"].ToString()).ToString("dd/MM/yyyy");
                //TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                //TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                //TxtLoanAmount.Text = SelectDtData.Rows[i]["LoanAmount"].ToString();
                //numericUpDownMM.Text = SelectDtData.Rows[i]["LoanPeriodMonth"].ToString();
                //numericUpDownYY.Text = SelectDtData.Rows[i]["LoanPeriodYear"].ToString();
                //TxtSubject.Text = SelectDtData.Rows[i]["Subject"].ToString();
                //if (!string.IsNullOrEmpty(SelectDtData.Rows[i]["EffectiveDate"].ToString()))
                //{
                //    TxtEffectiveDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["EffectiveDate"].ToString()).ToString("dd/MM/yyyy");
                //}
                //else
                //{
                //    TxtEffectiveDate.Text = "";
                //}
                //richTxtDescription.Text = SelectDtData.Rows[i]["Description"].ToString();



            }
            else if (MdlAuto.StrApprovalStage == "2nd Level")
            {
                LblApprovedBy1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved.Text = EmployeeName;
                TxtLoanRequestNo.Text = MdlAuto.StrRequestNo;
                TxtLoanRequestDate.Text = Convert.ToDateTime(SW.SWGet_Name("LoanRequestDate", "Tbl_LoanRequest", "LoanRequestNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtLoanAmount.Text = SW.SWGet_Name("LoanAmount", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                numericUpDownMM.Text = SW.SWGet_Name("LoanPeriodMonth", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                numericUpDownMM.Text = SW.SWGet_Name("LoanPeriodYear", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtSubject.Text = SW.SWGet_Name("Subject", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtEffectiveDate.Text = SW.SWGet_Name("Effectivedate", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                richTxtDescription.Text = SW.SWGet_Name("Remarks", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
            }
            else if (MdlAuto.StrApprovalStage == "3rd Level")
            {
                LblApprovedBy1.Visible = true;
                LblRemarksReason1.Visible = true;
                txtApproved.Text = EmployeeName;
                TxtLoanRequestNo.Text = MdlAuto.StrRequestNo;
                TxtLoanRequestDate.Text = Convert.ToDateTime(SW.SWGet_Name("LoanRequestDate", "Tbl_LoanRequest", "LoanRequestNo", MdlAuto.StrRequestNo)).ToString("dd/MM/yyyy");
                TxtEmployeeCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text);
                TxtLoanAmount.Text = SW.SWGet_Name("LoanAmount", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                numericUpDownMM.Text = SW.SWGet_Name("LoanPeriodMonth", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                numericUpDownMM.Text = SW.SWGet_Name("LoanPeriodYear", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtSubject.Text = SW.SWGet_Name("Subject", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                TxtEffectiveDate.Text = SW.SWGet_Name("Effectivedate", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
                richTxtDescription.Text = SW.SWGet_Name("Remarks", "Tbl_LoanRequest", "LoanRequestNo", TxtLoanRequestNo.Text);
            }
        }
        private void CodeGen()
        {           
            
            IntIncNo = SW.SWGetMaxCode("Tbl_LoanApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            txtLoanApprovalNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo));
            TxtLoanApprovalDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            txtAccyear.Text = MdlAuto.StrAccYear;
        }
      
       
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertLoanRequestApproval(StrFlagtype);
            }
        }

        private void InsertLoanRequestApproval(String Type)
        {
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_LoanApproval", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                txtLoanApprovalNo.Text = Convert.ToString(String.Format("{0:D4}", IntIncNo));
            }            
            string Flag;
            if (txtForappName.Text != "")
            {
                Flag = "0";
            }
            else
            {
                Flag = "1";
            }

            DataTable dt = new DataTable();
            dt = BL.LoanRequestApproval(txtLoanApprovalNo.Text + '/' + txtAccyear.Text, TxtLoanApprovalDate.Text, txtLoanApprovalNo.Text, txtAccyear.Text,
                TxtLoanRequestNo.Text, TxtEmployeeCode.Text, TxtLoanAmount.Text, numericUpDownMM.Text,
                numericUpDownYY.Text,TxtEffectiveDate.Text,TxtPreviousLoanReqNo.Text,txtbalanceAmount.Text,txtAppcode.Text,txtForAppCode.Text,
                Flag,CmbStatus.Text,txtRemark.Text, MdlAuto.StrUserName, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"), Type);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Loan Approval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbStatus.SelectedIndex = -1;
                CodeGen();
                txtApproved.Text = MdlAuto.StrUserName;
                txtAppcode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);    
              //  this.Close();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
          }

       
        private void FrmLoanApproval_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {

                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("HR", "Loan Approval");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
                        
        }

        private void FrmLoanApproval_KeyPress(object sender, KeyPressEventArgs e)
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Loan Approval");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    CmbStatus.SelectedIndex = -1;
                   // this.Close();
                    CodeGen();
                    txtApproved.Text = MdlAuto.StrUserName;
                    txtAppcode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);    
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (txtForappName.Text == "")
                {
                    if (CmbStatus.Text == "")
                    {
                        MessageBox.Show("Choose the Approved Status");
                        CmbStatus.Focus();
                        return;
                    }
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    //CmbStatus.Text = "Not-Approved";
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

        private void TxtLoanAmount_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    Double Salary = 0.00;
            //    Salary = Convert.ToDouble(SW.SWGetTblFld("Amount", "Tbl_PayElementMapDt", "EmployeeCode", TxtEmployeeCode.Text, "ElementCode", "SALARY", "", ""));
            //    if (TxtLoanAmount.Text != "")
            //    {
            //        if (Convert.ToDouble(TxtLoanAmount.Text) > (Salary * 3))
            //        {
            //            MessageBox.Show("Maximum Amount Rs." + (Salary * 3) + " Allowed", CompanyName);
            //            TxtLoanAmount.Text = "0";
            //            TxtLoanAmount.Focus();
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

        private void FrmLoanApproval_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Loan Approval", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Loan Approval", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void DTPEff_ValueChanged(object sender, EventArgs e)
        {
            if (DTPEff.Text != "")
            {

                TxtEffectiveDate.Text = Convert.ToDateTime(DTPEff.Text).ToString("dd/MM/yyyy");
            }
        }

        private void txtForappName_TextChanged(object sender, EventArgs e)
        {
            if (txtForappName.Text != "")
            {
                CmbStatus.Text = "Yes";
                CmbStatus.Enabled = false;

            }
            else
            {
                CmbStatus.Enabled = true;
            }

        }

        private void txtForappName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ForwardApprove");
            SWOT_MFG.FrmView frmv = new SWOT_MFG.FrmView(this, "LoanApproval");
            frmv.ShowDialog();
        }

        private void txtForappName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ForwardApprove");
                SWOT_MFG.FrmView frmv = new SWOT_MFG.FrmView(this, "LoanApproval");
                frmv.ShowDialog();
            }
        }

        private void txtForappName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keycodes = (int)Keys.F1;
                if ((int)e.KeyCode == keycodes)
                {
                    Callsearch("ForwardApprove");
                    SWOT_MFG.FrmView frmv = new SWOT_MFG.FrmView(this, "LoanApproval");
                    frmv.ShowDialog();
                    e.Handled = true;
                }
                else
                {
                    e.Handled = true;
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLoanRequestNo_Enter(object sender, EventArgs e)
        {
            help1.Visible = true;
        }

        private void TxtLoanRequestNo_Leave(object sender, EventArgs e)
        {
            help1.Visible = false;
        }

        private void txtForappName_Leave(object sender, EventArgs e)
        {
            Forhelp1.Visible = true;
        }

        private void txtForappName_Enter(object sender, EventArgs e)
        {
            Forhelp1.Visible = false;
        }

       
    }
}
