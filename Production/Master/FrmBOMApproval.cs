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
    public partial class FrmBOMApproval : Form
    {
        SWOTCommon SW = new SWOTCommon();     
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, Approveditem, ApproveditemUser;
        private ReportDocument RptOut;
   

        public FrmBOMApproval()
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
        public void SWGridColor(DataGridView GV)
        {
            Color a = ColorTranslator.FromHtml("#48d1cc");
            Color b = ColorTranslator.FromHtml("#233E6D");
            GV.ColumnHeadersDefaultCellStyle.BackColor = a;
            GV.ColumnHeadersDefaultCellStyle.ForeColor = b;
            GV.RowHeadersDefaultCellStyle.BackColor = a;
            GV.RowHeadersDefaultCellStyle.ForeColor = b;
            GV.DefaultCellStyle.SelectionBackColor = a;
            GV.DefaultCellStyle.SelectionForeColor = b;

            GV.EnableHeadersVisualStyles = false;
            GV.BackgroundColor = Color.Snow;
            GV.TopLeftHeaderCell.Value = "SI No";

            GV.DefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Regular, GraphicsUnit.Point);
            GV.ColumnHeadersDefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Bold, GraphicsUnit.Point);
            GV.RowHeadersDefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Bold, GraphicsUnit.Point);
        }
        private void FrmBOMApproval_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GridBOM);
                SW.SWLabelColor(this);
                SWGridColor(GrdBOMApproval);
                SW.SWRowHeaderNo(GrdBOMApproval);
                SW.SetFunctionalrights("Production", "BOM Approval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdBOMApproval.Enabled = true;
                GrpRevision.Visible = false;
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
                SW.SetFunctionalrights("Production", "BOM Approval");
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
            //DtData.Columns.Add(new DataColumn("IssueNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("IssueDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("MainGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Approval", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            DtData.Columns.Add(new DataColumn("RevNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Reason", typeof(String)));

            for (int i = 0; i < GrdBOMApproval.RowCount ; i++)
            {
                String Approved = Convert.ToString(GrdBOMApproval.Rows[i].Cells[13].Value);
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
                    DRow["ItemCode"] = Convert.ToString(GrdBOMApproval.Rows[i].Cells[0].Value);
                    //DRow["IssueNo"] = Convert.ToString(GrdBOMApproval.Rows[i].Cells[2].Value);
                    //DRow["IssueDate"] = Convert.ToString(GrdBOMApproval.Rows[i].Cells[3].Value); 
                    DRow["MainGroupCode"] = Convert.ToString(GrdBOMApproval.Rows[i].Cells[5].Value);
                    DRow["SubGroupCode"] = Convert.ToString(GrdBOMApproval.Rows[i].Cells[7].Value);                    
                    DRow["Approval"] = ChkApproved;
                    DRow["RevNo"] = Convert.ToString(GrdBOMApproval.Rows[i].Cells[10].Value);
                    DRow["Reason"] = Convert.ToString(GrdBOMApproval.Rows[i].Cells[11].Value);                    
                    DRow["Remarks"] = Convert.ToString(GrdBOMApproval.Rows[i].Cells[14].Value);
                    DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["EntryDate"] = Convert.ToString(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    Approveditem = Approveditem + "Item " + " " + j + ":" + " " + Convert.ToString(GrdBOMApproval.Rows[i].Cells[0].Value) + "  " + "----> " + Convert.ToString(GrdBOMApproval.Rows[i].Cells[2].Value) + Environment.NewLine;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    j++;
                }
            }

            DtInsert = BL.BOMApproval(DtAllocate,"Insert", "");
          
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
                //    DtUser = BL.BOMApproval(DtAllocate, "UserId", "");
                //    if (DtUser.Rows.Count > 0)
                //    {
                //        for (int i = 0; i < DtUser.Rows.Count; i++)
                //        {
                //            String UserId = DtUser.Rows[i]["UserID"].ToString();
                //            if (UserId != "")
                //            {
                //                DataTable DtUser1 = new DataTable();
                //                DtUser1 = BL.BOMApproval(DtAllocate, "Mail", DtUser.Rows[i]["UserID"].ToString());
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

                GrdBOMApproval.Rows.Clear();   
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Production", "BOM Approval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DisplayBOMDetails();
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
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "PRODUCTION TEAM" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "BOM Approval";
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
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "PRODUCTION TEAM" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "BOM APPROVAL";
            mail.Body = Msg + Msg1 + Environment.NewLine + Msg3;
            //mail.CC.Add("Vamsi.g@swottech.in");
            mail.CC.Add("Balaji.g@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("Balaji.g@swottech.in", "baji5517");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            //MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
                                                                                  
        private void GrdBOMApproval_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdBOMApproval.CurrentCell.ColumnIndex == 8 && (Convert.ToString(GrdBOMApproval.CurrentRow.Cells[3].Value) != "" || GrdBOMApproval.CurrentRow.Cells[3].Value != null))
                {
                    //FrmRptView frmrep = new FrmRptView("Reports\\PurIndentTran.rpt", ("({Tbl_PurIndentHd.Indent_No} = '") + Convert.ToString(GrdBOMApproval.CurrentRow.Cells[0].Value) + "')", "Bt", "", "", 0, "");
                    //frmrep.Show();
                }



                //if (GrdBOMApproval.CurrentCell.ColumnIndex == 11)
                //{
                //    //if (Convert.ToInt16(GrdBOMApproval.CurrentRow.Cells[7].Value)!=0)
                //    //{
                //    GrpRevision.Visible = true;
                //    TxtItemCode.Text = Convert.ToString(GrdBOMApproval.CurrentRow.Cells[2].Value);
                //    TxtItemName.Text = Convert.ToString(GrdBOMApproval.CurrentRow.Cells[3].Value);
                //    DisplayHdTable(Convert.ToString(GrdBOMApproval.CurrentRow.Cells[2].Value), "SelectCheckRev", Convert.ToInt16(GrdBOMApproval.CurrentRow.Cells[9].Value));
                //    DisplayDtTable(Convert.ToString(GrdBOMApproval.CurrentRow.Cells[2].Value), "SelectRevDt", Convert.ToInt16(GrdBOMApproval.CurrentRow.Cells[9].Value));
                //    //DisplayInner(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectInner");
                //    //DisplayDtRevTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectRev");

                //    TxtItemCode.Focus();
                //    ChkRev.Visible = true;
                //    BtnSubmit.Visible = true;
                //    ChkRev.Enabled = true;
                //    //}
                //}
                if (GrdBOMApproval.CurrentCell.ColumnIndex == 12)
                {
                    MdlAuto.BomApprove = 1;
                    MdlAuto.BomPart = Convert.ToString(GrdBOMApproval.CurrentRow.Cells[0].Value);
                    MdlAuto.RevNo = Convert.ToInt16(GrdBOMApproval.CurrentRow.Cells[10].Value);
                    FrmBom FlowProcess = new FrmBom();
                    FlowProcess.Show();


                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void DisplayHdTable(string PartNo, string FlagType, int RevisionNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.BOMApprovalSelect(FlagType, PartNo, RevisionNo);
                if (Dt.Rows.Count > 0)
                {
                    TxtItemCode.Text = Dt.Rows[0]["ItemCode"].ToString();
                    TxtItemName.Text = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text, "", "", "", "");
                    TxtMainGroup.Text = Dt.Rows[0]["MainGroup"].ToString();
                    TxtSubGroup.Text = Dt.Rows[0]["SubGroup"].ToString();
                    TxtWeight.Text = Dt.Rows[0]["Weight"].ToString();
                    txtDrawNo.Text = Dt.Rows[0]["DrawingNo"].ToString();
                    TxtApprovedBy.Text = Dt.Rows[0]["ApprovedBy"].ToString();
                    TxtPreparedBy.Text = Dt.Rows[0]["PreparedBy"].ToString();
                    TxtRevRec.Text = Dt.Rows[0]["Reason"].ToString();
                    if (Dt.Rows[0]["RevDate"].ToString() != "")
                    {
                        txtRevDt.Text = Convert.ToString(Convert.ToDateTime(Dt.Rows[0]["RevDate"].ToString()).ToString("dd/MM/yyyy"));
                    }
                    else
                    {
                        txtRevDt.Text = "";
                    }
                    txtCustRev.Text = RevisionNo.ToString();
                    if (txtCustRev.Text == "0")
                    {
                        ChkRev.Checked = false;
                        txtRevDt.Visible = false;
                        TxtRevRec.Visible = false;
                        txtCustRev.Visible = false;
                        DTP1.Visible = false;
                        label7.Visible = false;
                        lbldate.Visible = false;
                        LblRevNo.Visible = false;
                        LblRevRec.Visible = false;
                        LblRevDate.Visible = false;
                    }
                    else
                    {
                        ChkRev.Checked = true;
                        txtRevDt.Visible = true;
                        TxtRevRec.Visible = true;
                        txtCustRev.Visible = true;
                        DTP1.Visible = true;
                        label7.Visible = true;
                        lbldate.Visible = true;
                        LblRevNo.Visible = true;
                        LblRevRec.Visible = true;
                        LblRevDate.Visible=true;

                    }

                    ChkRev.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string FlagType, string PartNo, int RevisionNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.BOMApprovalSelect(PartNo, FlagType, RevisionNo);
                if (Dt.Rows.Count > 0)
                {
                    GridBOM.Rows.Clear();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GridBOM.Rows.Add();
                        GridBOM.Rows[i].Cells[0].Value = Dt.Rows[i]["GroupCode"].ToString();
                        GridBOM.Rows[i].Cells[2].Value = Dt.Rows[i]["GrdItemCode"].ToString();
                        GridBOM.Rows[i].Cells[3].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["GrdItemCode"].ToString(), "", "", "", "");
                        GridBOM.Rows[i].Cells[4].Value = Dt.Rows[i]["DrawingNoGrd"].ToString();
                        GridBOM.Rows[i].Cells[5].Value = Dt.Rows[i]["CutLength"].ToString();
                        GridBOM.Rows[i].Cells[6].Value = Dt.Rows[i]["CutAllowance"].ToString();
                        GridBOM.Rows[i].Cells[7].Value = Dt.Rows[i]["EndBit"].ToString();
                        GridBOM.Rows[i].Cells[8].Value = Dt.Rows[i]["Norms"].ToString();
                        GridBOM.Rows[i].Cells[9].Value = Dt.Rows[i]["UOM"].ToString();
                        GridBOM.Rows[i].Cells[10].Value = Dt.Rows[i]["EndKgs"].ToString();
                        GridBOM.Rows[i].Cells[11].Value = Dt.Rows[i]["Weight"].ToString();
                        GridBOM.Rows[i].Cells[12].Value = Dt.Rows[i]["CustNorms"].ToString();
                        GridBOM.Rows[i].Cells[13].Value = Dt.Rows[i]["Scrap"].ToString();
                        GridBOM.Rows[i].Cells[14].Value = Dt.Rows[i]["FcWeight"].ToString();
                        GridBOM.Rows[i].Cells[15].Value = Dt.Rows[i]["Stand"].ToString();
                        GridBOM.Rows[i].Cells[16].Value = Dt.Rows[i]["Grade"].ToString();

                        GridBOM.Rows[i].Cells[18].Value = Dt.Rows[i]["EqualItemCode"].ToString();
                        GridBOM.Rows[i].Cells[19].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["EqualItemCode"].ToString());
                        GridBOM.Rows[i].Cells[20].Value = Dt.Rows[i]["Remarks"].ToString();

                        ChkRev.Visible = true;
                    }
                    SW.SWRowHeaderNo(GridBOM);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

     private void GrdBOMApproval_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBOMApproval, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdBOMApproval);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdBOMApproval.Rows.Insert(GrdBOMApproval.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdBOMApproval);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBOMApproval_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBOMApproval);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkAppInd_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkAppItem.Checked == true)
                {
                    TxtPartCode.Clear();
                    txtpartName.Clear();
                    BtnSubmit.Enabled = false;
                    DisplayAppDetails();                   
                    //GrdBOMApproval.Columns[6].Visible = true;
                }
                else
                {
                    TxtPartCode.Clear();
                    txtpartName.Clear();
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
                GrdBOMApproval.Rows.Clear();
                DataTable DT = BL.BOMApprovalSelect("FillApprovedBOM", TxtPartCode.Text, 0);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GrdBOMApproval.Rows.Add();
                        GrdBOMApproval.Rows[i].Cells[0].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdBOMApproval.Rows[i].Cells[1].Value = DT.Rows[i]["CustomerPartNo"].ToString();
                        GrdBOMApproval.Rows[i].Cells[2].Value = DT.Rows[i]["ItemName"].ToString();
                        GrdBOMApproval.Rows[i].Cells[10].Value = DT.Rows[i]["RevNo"].ToString();
                        GrdBOMApproval.Rows[i].Cells[11].Value = DT.Rows[i]["Reason"].ToString();
                        if (Convert.ToString(DT.Rows[i]["Approval"]) == "1")
                        {
                            GrdBOMApproval.Rows[i].Cells[13].Value = true;
                        }
                        else
                        {
                            GrdBOMApproval.Rows[i].Cells[13].Value = false;
                        }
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
                GrdBOMApproval.Rows.Clear();
                DataTable DT = BL.BOMApprovalSelect("FillUnApprovedBOM",TxtPartCode.Text,0);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GrdBOMApproval.Rows.Add();
                        GrdBOMApproval.Rows[i].Cells[0].Value = DT.Rows[i]["PartCode"].ToString();

                        GrdBOMApproval.Rows[i].Cells[1].Value = DT.Rows[i]["CustomerPartNo"].ToString();
                        GrdBOMApproval.Rows[i].Cells[2].Value = DT.Rows[i]["ItemName"].ToString();
                        GrdBOMApproval.Rows[i].Cells[10].Value = DT.Rows[i]["RevNo"].ToString();
                        GrdBOMApproval.Rows[i].Cells[11].Value = DT.Rows[i]["RevReason"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }                    
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";

                    String Temp = "";
                    Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "Item Approval", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                    if (Temp == "")
                    {
                        MdlAuto.StrUpate = "0";
                    }
                    else
                    {
                        MdlAuto.StrUpate = "1";
                    }

                    //if (MdlAuto.StrUpate == "0")
                    //{
                    //    MessageBox.Show("Save Not Alloewd", SW.strCompanyName);
                    //    return;
                    //}

                    SW.SetFunctionalrights("Production", "BOM Approval");
                    SW.SWTxtBoxReadOnlyFalse(this);
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdBOMApproval.Enabled = true;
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "BOM Approval");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdBOMApproval.Rows.Clear();     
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

        private void GrdBOMApproval_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBOMApproval);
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
                for (int i = 0; i < GrdBOMApproval.Rows.Count - 1; i++)
                {
                    GrdBOMApproval.Rows[i].Cells[13].Value = true;
                }
            }
            else
            {
                for (int i = 0; i < GrdBOMApproval.Rows.Count - 1; i++)
                {
                    GrdBOMApproval.Rows[i].Cells[13].Value = false;
                }
            }
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
           
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
            GrpRevision.Visible = false;
            GrpBox2.Visible = true;
            GrdBOMApproval.Visible = true;
            GridBOM.Rows.Clear();
            SW.SWCntrlsClear(this);
        }

        private void LoadReport()
        { 
            string ToEmail = "nb@mayaappliances.com";
            string FromEmail = "erp@mayaappliances.com";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.mayaappliances.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Item are approved" + Environment.NewLine;
            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Production Team" + Environment.NewLine + "ISMART.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "BOM APPROVAL ";
            mail.Body = Msg + Msg1 + Environment.NewLine + Msg3;
            mail.CC.Add("em@mayaappliances.com");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("erp@mayaappliances.com", "NEWS@erp");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (ChkAppItem.Checked == false)
                {
                    Callsearch("UnAppPartCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomApproval");
                    FrmV.Show(this);
                }
                else
                {
                    Callsearch("AppPartCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomApproval");
                    FrmV.Show(this);
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (ChkAppItem.Checked == false)
                        {
                            Callsearch("UnAppPartCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomApproval");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("AppPartCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomApproval");
                            FrmV.Show(this);
                        }
                            
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (ChkAppItem.Checked == false)
                    {
                        Callsearch("UnAppPartCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomApproval");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        Callsearch("AppPartCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BomApproval");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                      
                      
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtPoNo_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    
                       case "UnAppPartCode":
                        SW.SWComSearch("select distinct a.PartCode,b.ItemName,b.CustomerPartNo From Tbl_BOMRev A,Tbl_ItemHd b where  A.PartCode = b.ItemCode  and  A.PartCode+convert(nvarchar(10),a.RevNo) Not in (Select ItemCode+convert(nvarchar(10),RevNo) from Tbl_BOMApproval)", "UnAppPartCode", "a.PartCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                      case "AppPartCode":
                        SW.SWComSearch("select  distinct A.ItemCode,D.ItemName,b.CustomerPartNo From Tbl_BOMApproval A,Tbl_ItemHd D where A.ItemCode = D.ItemCode ", "AppPartCode", "A.ItemCode", "D.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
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

                    case "UnAppPartCode":
                        TxtPartCode.Text = FrmView.listvar;
                        txtpartName.Text = FrmView.ListSubVar;
                        break;
                    case "AppPartCode":
                        TxtPartCode.Text = FrmView.listvar;
                        txtpartName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkAppItem.Checked == true)
                {
                   
                    BtnSubmit.Enabled = false;
                    DisplayAppDetails();
                   
                }
                else
                {
                    BtnSubmit.Enabled = true;
                    DisplayBOMDetails();
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

    }
}
