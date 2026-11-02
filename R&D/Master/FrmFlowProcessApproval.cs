using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;


namespace SWOT_MFG
{
    public partial class FrmFlowProcessApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();     
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, Approveditem, ApproveditemUser;  

        public FrmFlowProcessApproval()
        {
            InitializeComponent();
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

        private void FrmBOMApproval_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdFlowProApproval);
                SW.SWRowHeaderNo(GrdFlowProApproval);
                
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Process Approval");
                }
             
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdFlowProApproval.Enabled = true;               
                DisplayBOMDetails();
                //GrdBOMApproval.Columns[6].Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmBOMApproval_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmBOMApproval_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Process Approval");
                }
              
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }       
        
        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();                     
            DataRow DRow = null;
            int j = 1;
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("MainGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Approval", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevReason", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdFlowProApproval.RowCount ; i++)
            {
                String Approved = Convert.ToString(GrdFlowProApproval.Rows[i].Cells[9].Value);
                String ChkApproved;
                if (Approved == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }
                if (ChkApproved == "1")
                {
                    DRow = DtData.NewRow();
                    DRow["ItemCode"] = Convert.ToString(GrdFlowProApproval.Rows[i].Cells[0].Value);
                    DRow["MainGroupCode"] = Convert.ToString(GrdFlowProApproval.Rows[i].Cells[3].Value);
                    DRow["SubGroupCode"] = Convert.ToString(GrdFlowProApproval.Rows[i].Cells[5].Value);                    
                    DRow["Approval"] = ChkApproved;
                    DRow["RevNo"] = Convert.ToString(GrdFlowProApproval.Rows[i].Cells[10].Value);
                    DRow["RevReason"] = Convert.ToString(GrdFlowProApproval.Rows[i].Cells[11].Value);  
                    DRow["Remarks"] = Convert.ToString(GrdFlowProApproval.Rows[i].Cells[12].Value);
                    DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["EntryDate"] = Convert.ToString(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    Approveditem = Approveditem + "Item " + " " + j + ":" + " " + Convert.ToString(GrdFlowProApproval.Rows[i].Cells[0].Value) + "  " + "----> " + Convert.ToString(GrdFlowProApproval.Rows[i].Cells[2].Value) + Environment.NewLine;

                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    j++;
                }
            }

            DtInsert = BL.FlowProApproval(DtAllocate,"Insert","");
          
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //{
                //    String ApprovedBy = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                //    if (ApprovedBy != "")
                //    {
                //        LoadReport(ApprovedBy);
                //    }
                //    DataTable DtUser = new DataTable();
                //    DtUser = BL.FlowProApproval(DtAllocate, "UserId", "");
                //    if (DtUser.Rows.Count > 0)
                //    {
                //        for (int i = 0; i < DtUser.Rows.Count; i++)
                //        {
                //            String UserId = DtUser.Rows[i]["UserID"].ToString();
                //            if (UserId != "")
                //            {
                //                DataTable DtUser1 = new DataTable();
                //                DtUser1 = BL.FlowProApproval(DtAllocate, "Mail", DtUser.Rows[i]["UserID"].ToString());
                //                if (DtUser1.Rows.Count > 0)
                //                {
                //                    for (int k = 0; k < DtUser1.Rows.Count; k++)
                //                    {
                //                        ApproveditemUser = ApproveditemUser + "Item " + " " + (k + 1) + ":" + " " + DtUser1.Rows[k]["ItemCode"].ToString() + "  " + "---->" + DtUser1.Rows[k]["ItemName"].ToString() + Environment.NewLine;
                //                    }
                //                }
                //                String Employ = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", DtUser.Rows[i]["UserID"].ToString());
                //                String MailId = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", Employ);
                //                if (MailId != "")
                //                {
                //                    LoadReport1(MailId);
                //                }
                //            }
                //        }
                //    }
                //    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //}

                GrdFlowProApproval.Rows.Clear();   
                SW.SWCntrlsClear(this);
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Process Approval");
                }
               
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");                             
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void LoadReport(String Approved)
        {

            string ToEmail = Approved;
            string FromEmail = "Balaji.g@swottech.in";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Item are approved" + Environment.NewLine;
            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "R&D Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "FLOW PROCESS APPROVAL";
            mail.Body = Msg + Msg1 + Environment.NewLine + Msg3;
            //mail.CC.Add("Vamsi.g@swottech.in");
            mail.CC.Add("Balaji.g@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("Balaji.g@swottech.in", "baji5517");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            //MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        }
        private void LoadReport1(string mailif)
        {

            string ToEmail = mailif;
            string FromEmail = "Balaji.g@swottech.in";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Item are approved" + Environment.NewLine;
            string Msg1 = Environment.NewLine + ApproveditemUser;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "R&D Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "FLOW PROCESS APPROVAL";
            mail.Body = Msg + Msg1 + Environment.NewLine + Msg3;
            //mail.CC.Add("Vamsi.g@swottech.in");
            mail.CC.Add("Balaji.g@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("Balaji.g@swottech.in", "baji5517");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            //MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        private void ChkAppInd_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkAppItem.Checked == true)
                {
                    BtnSubmit.Enabled = false;
                    DisplayAppDetails();                   
                    //GrdBOMApproval.Columns[6].Visible = true;
                }
                else
                {
                    BtnSubmit.Enabled = true;
                    DisplayBOMDetails();                    
                    //GrdBOMApproval.Columns[6].Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayAppDetails()
        {
            try
            {
                GrdFlowProApproval.Rows.Clear();
                DataTable DT = BL.FlowProApprovalSelect("FillApprovedFlowProcess","",0,"","");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GrdFlowProApproval.Rows.Add();
                        GrdFlowProApproval.Rows[i].Cells[0].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[1].Value = DT.Rows[i]["CustomerPartNo"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[2].Value = DT.Rows[i]["ItemName"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[3].Value = DT.Rows[i]["MainGroup"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[4].Value = DT.Rows[i]["MainGroupName"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[5].Value = DT.Rows[i]["SubGroup"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[6].Value = DT.Rows[i]["SubGroupName"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[10].Value = DT.Rows[i]["RevNo"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[11].Value = DT.Rows[i]["RevReason"].ToString();
                       
                        if (Convert.ToString(DT.Rows[i]["Approval"]) == "1")
                        {
                            GrdFlowProApproval.Rows[i].Cells[9].Value = true;
                        }
                        else
                        {
                            GrdFlowProApproval.Rows[i].Cells[9].Value = false;
                        }
                        GrdFlowProApproval.Rows[i].Cells[12].Value = DT.Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }        
        }

        private void DisplayBOMDetails()
        {
            try
            {
                GrdFlowProApproval.Rows.Clear();
                DataTable DT = BL.FlowProApprovalSelect("FillUnApprovedFlowProcess","",0,"","");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GrdFlowProApproval.Rows.Add();
                        GrdFlowProApproval.Rows[i].Cells[0].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[1].Value = DT.Rows[i]["CustomerPartNo"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[2].Value = DT.Rows[i]["ItemName"].ToString(); 
                        GrdFlowProApproval.Rows[i].Cells[3].Value = DT.Rows[i]["MainGroup"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[4].Value = DT.Rows[i]["MainGroupName"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[5].Value = DT.Rows[i]["SubGroup"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[6].Value = DT.Rows[i]["SubGroupName"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[10].Value = DT.Rows[i]["RevNo"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[11].Value = DT.Rows[i]["RevReason"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "Process Approval");
                }
               
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdFlowProApproval.Rows.Clear();     
                    SW.SWCntrlsClear(this);                                
                    DisplayBOMDetails();                
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);               
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GrdFlowProApproval.Rows.Count - 1; i++)
                {
                    GrdFlowProApproval.Rows[i].Cells[9].Value = true;
                }
            }
            else
            {
                for (int i = 0; i < GrdFlowProApproval.Rows.Count - 1; i++)
                {
                    GrdFlowProApproval.Rows[i].Cells[9].Value = false;
                }
            }
        }

        private void GrdFlowProApproval_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFlowProApproval);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFlowProApproval_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFlowProApproval);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFlowProApproval_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdFlowProApproval, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdFlowProApproval);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdFlowProApproval.Rows.Insert(GrdFlowProApproval.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdFlowProApproval);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFlowProApproval_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdFlowProApproval.CurrentCell.ColumnIndex == 7 && (Convert.ToString(GrdFlowProApproval.CurrentRow.Cells[0].Value) != "" || GrdFlowProApproval.CurrentRow.Cells[0].Value != null))
                {
                    //FrmRptView frmrep = new FrmRptView("Reports\\PurIndentTran.rpt", ("({Tbl_PurIndentHd.Indent_No} = '") + Convert.ToString(GrdBOMApproval.CurrentRow.Cells[0].Value) + "')", "Bt", "", "", 0, "");
                    //frmrep.Show();
                }

                if (GrdFlowProApproval.CurrentCell.ColumnIndex == 8)
                {
                    MdlAuto.BomApprove = 1;
                    MdlAuto.BomPart = Convert.ToString(GrdFlowProApproval.CurrentRow.Cells[0].Value);
                    MdlAuto.RevNo = Convert.ToInt16(GrdFlowProApproval.CurrentRow.Cells[10].Value);
                    frmFlowProcess FlowProcess = new frmFlowProcess();
                    FlowProcess.Show();

                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string PartNo, string FlagType, int RevisionNo)
        {
            try
            {
                DataTable Dt = new DataTable();


                Dt = BL.FlowProApprovalSelect(FlagType,PartNo, RevisionNo,"","");
                if (Dt.Rows.Count > 0)
                {
                  
  
                }
                  
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void BtnSubmit_Click_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";

                    //String Temp = "";
                    //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "Item Approval", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                    //if (Temp == "")
                    //{
                    //    MdlAuto.StrUpate = "0";
                    //}
                    //else
                    //{
                    //    MdlAuto.StrUpate = "1";
                    //}

                    //if (MdlAuto.StrUpate == "0")
                    //{

                    //    MessageBox.Show("Save Not Alloewd", SW.strCompanyName);
                    //    return;
                    //}

                    if (MdlAuto.ModuleName == "Production")
                    {
                       SW.SetFunctionalrights("Production", "Process Approval");
                    }
                    
                    SW.SWTxtBoxReadOnlyFalse(this);
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdFlowProApproval.Enabled = true;
                    if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        DisplayBOMDetails();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LoadReport()
        {

            string ToEmail = "nb@mayaappliances.com";         
            string FromEmail = "erp@mayaappliances.com";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.mayaappliances.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Item are approved" + Environment.NewLine;
            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "R&D Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "FLOW PROCESS APPROVAL ";
            mail.Body = Msg + Msg1 + Environment.NewLine + Msg3;
            mail.CC.Add("rnd@mayaappliances.com");
            mail.CC.Add("em@mayaappliances.com");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("erp@mayaappliances.com", "NEWS@erp");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ItemCode":
                        string str1 = "select Distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_FlowProcessRev a,Tbl_ItemHd B,Tbl_MainGroup C,Tbl_ItemSubGroup d where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and b.SubGroup=d.SubGroupCode and d.MainGroupCode=b.MainGroup and a.ItemCode+a.RevNo not in(select ItemCode+convert(nvarchar(10),RevNo) from Tbl_FlowProApproval)";

                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "A.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtMainGrpCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGrpCode.Text + "'";
                        }

                        if (TxtSubGrpCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGrpCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "ItemCode", "a.ItemCode", "b.ItemName", this, "where", " Item Code", "Item Name", "desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");


                        break;
                    case "MainGroup":
                        string str2 = "select Distinct b.MainGroup,c.MainGroupName from Tbl_FlowProcessRev a,Tbl_ItemHd B,Tbl_MainGroup C,Tbl_ItemSubGroup d where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and b.SubGroup=d.SubGroupCode and d.MainGroupCode=b.MainGroup and a.ItemCode+a.RevNo not in(select ItemCode+convert(nvarchar(10),RevNo) from Tbl_FlowProApproval)";

                        if (TxtItemCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "A.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtMainGrpCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGrpCode.Text + "'";
                        }

                        if (TxtSubGrpCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGrpCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "MainGroup", "b.MainGroup", "c.MainGroupName", this, "where", " MainGroup Code", "MainGroup Name", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        break;
                    case "SubGroup":
                        string str3 = "select Distinct b.SubGroup,d.SubGroupName from Tbl_FlowProcessRev a,Tbl_ItemHd B,Tbl_MainGroup C,Tbl_ItemSubGroup d where a.ItemCode=b.ItemCode and b.MainGroup=c.MainGroupCode and b.SubGroup=d.SubGroupCode and d.MainGroupCode=b.MainGroup and a.ItemCode+a.RevNo not in(select ItemCode+convert(nvarchar(10),RevNo) from Tbl_FlowProApproval)";

                        if (TxtItemCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "A.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtMainGrpCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "b.MainGroup=" + "'" + TxtMainGrpCode.Text + "'";
                        }

                        if (TxtSubGrpCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "b.SubGroup=" + "'" + TxtSubGrpCode.Text + "'";
                        }

                        SW.SWComSearch(str3, "SubGroup", "b.SubGroup", "d.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;                        
                        break;                    

                    case "MainGroup":
                        TxtMainGrpCode.Text = FrmView.listvar;
                        TxtMainGrpName.Text = FrmView.ListSubVar;
                        break;

                    case "SubGroup":
                        TxtSubGrpCode.Text = FrmView.listvar;
                        TxtSubGrpName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlowApproval");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {               
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlowApproval");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {                   
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlowApproval");
                        FrmV.Show(this);
                        e.Handled = true;                   
                }
                TxtItemName.Clear();
                TxtItemCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlowApproval");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrpCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlowApproval");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtMainGrpCode.Clear();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlowApproval");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtMainGrpCode.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainGrpCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHlp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGrpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SubGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlowApproval");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGrpCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGrpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlowApproval");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSubGrpCode.Clear();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGrpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FlowApproval");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSubGrpCode.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGrpCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                GrdFlowProApproval.Rows.Clear();
                DataTable DT = BL.FlowProApprovalSelect("Process", TxtItemCode.Text, 0, TxtMainGrpCode.Text, TxtSubGrpCode.Text);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GrdFlowProApproval.Rows.Add();
                        GrdFlowProApproval.Rows[i].Cells[0].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[1].Value = DT.Rows[i]["CustomerPartNo"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[2].Value = DT.Rows[i]["ItemName"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[3].Value = DT.Rows[i]["MainGroup"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[4].Value = DT.Rows[i]["MainGroupName"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[5].Value = DT.Rows[i]["SubGroup"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[6].Value = DT.Rows[i]["SubGroupName"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[10].Value = DT.Rows[i]["RevNo"].ToString();
                        GrdFlowProApproval.Rows[i].Cells[11].Value = DT.Rows[i]["RevReason"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtMainGrpCode.Clear();
            TxtMainGrpName.Clear();
            TxtSubGrpCode.Clear();
            TxtSubGrpName.Clear();
            DisplayBOMDetails();
        }

        private void GrpBox2_Enter(object sender, EventArgs e)
        {

        }

    }
}
