using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmSubPricePanelApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        SWOTCommon SW1 = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, Approveditem, ApproveditemUser;
        //String StrAction, ErrorResult;
        private int Approval = 6;

        public FrmSubPricePanelApproval()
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

        private void BtnEnable()
        {
            if (GridPricePanelApproval.Rows.Count == 1)
            {
                BtnSubmit.Hide();
            }
            else
            {
                BtnSubmit.Visible = true;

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

        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("VendorCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Approval", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevReason", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));

            for (int i = 0; i < GridPricePanelApproval.Rows.Count; i++)
            {
                String Approved = Convert.ToString(GridPricePanelApproval[i, 6]);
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
                    DRow["VendorCode"] = Convert.ToString(GridPricePanelApproval[i, 1]);
                    DRow["RevNo"] = Convert.ToString(GridPricePanelApproval[i, 3]);
                    DRow["RevReason"] = Convert.ToString(GridPricePanelApproval[i, 4]);
                    DRow["Approval"] = ChkApproved;
                    DRow["Remarks"] = Convert.ToString(GridPricePanelApproval[i, 7]);
                    DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["EntryDate"] = SW.SWDateNow().ToString();
                    Approveditem = Approveditem + "Vendor " + " " + i + ":" + " " + Convert.ToString(GridPricePanelApproval[i, 1]) + "  " + "----> " + Convert.ToString(GridPricePanelApproval[i, 2]) + Environment.NewLine;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    i++;
                }
            }

            DtInsert = BL.SubPricepanelApproval(DtAllocate,"Insert","");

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
                //    DtUser = BL.SubPricepanelApproval(DtAllocate, "UserId", "");
                //    if (DtUser.Rows.Count > 0)
                //    {
                //        for (int i = 0; i < DtUser.Rows.Count; i++)
                //        {
                //            String UserId = DtUser.Rows[i]["UserID"].ToString();
                //            if (UserId != "")
                //            {
                //                DataTable DtUser1 = new DataTable();
                //                DtUser1 = BL.SubPricepanelApproval(DtAllocate, "Mail", DtUser.Rows[i]["UserID"].ToString());
                //                if (DtUser1.Rows.Count > 0)
                //                {
                //                    for (int k = 0; k < DtUser1.Rows.Count; k++)
                //                    {
                //                        ApproveditemUser = ApproveditemUser + "Vendor " + " " + (k + 1) + ":" + " " + DtUser1.Rows[k]["PartyCode"].ToString() + "  " + "---->" + DtUser1.Rows[k]["PartyName"].ToString() + Environment.NewLine;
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
                GridPricePanelApproval.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Subcon Pricepanel Approval");
                StrAction = "Save";
                BtnSubmit.Text = "&Approve";
                DisplaySupPricePanelDetails();
                TxtVendorCode.Clear();
                TxtVendorName.Clear();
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
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "PURCHASE TEAM" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "SUBPICE PANEL APPROVAL";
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
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "PURCHASE TEAM" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "SUBPICE PANEL APPROVAL";
            mail.Body = Msg + Msg1 + Environment.NewLine + Msg3;
            //mail.CC.Add("Vamsi.g@swottech.in");
            mail.CC.Add("Balaji.g@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("Balaji.g@swottech.in", "baji5517");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            //MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void DisplayApprovalDetails()
        {
            GridPricePanelApproval.Rows.Count = 1;
            DataTable DT = BL.SubPricepanelApprovalSelect("FillApprovedSubApp","");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridPricePanelApproval.Rows.Add();
                    GridPricePanelApproval[i + 1, 1] = DT.Rows[i]["VendorCode"].ToString();
                    GridPricePanelApproval[i + 1, 2] = DT.Rows[i]["PartyName"].ToString();
                    GridPricePanelApproval[i + 1, 3] = DT.Rows[i]["RevNo"].ToString();
                    GridPricePanelApproval[i + 1, 4] = DT.Rows[i]["RevReason"].ToString();
                    if (Convert.ToString(DT.Rows[i]["Approval"]) == "1")
                    {
                        GridPricePanelApproval[i + 1, 6] = true;
                    }
                    else
                    {
                        GridPricePanelApproval[i + 1, 6] = false;
                    }
                    GridPricePanelApproval[i + 1, 7] = DT.Rows[i]["Remarks"].ToString();
                }
                SW.SWRowHeaderNocomp(GridPricePanelApproval);
            }
        }

        private void DisplaySupPricePanelDetails()
        {
            GridPricePanelApproval.Rows.Count = 1;
            DataTable DT = BL.SubPricepanelApprovalSelect("FillUnApprovedSubApp","");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridPricePanelApproval.Rows.Add();
                    GridPricePanelApproval[i + 1, 1] = DT.Rows[i]["SubContractCode"].ToString();
                    GridPricePanelApproval[i + 1, 2] = DT.Rows[i]["PartyName"].ToString();
                    GridPricePanelApproval[i + 1, 3] = DT.Rows[i]["RevNo"].ToString();
                    GridPricePanelApproval[i + 1, 4] = DT.Rows[i]["RevReason"].ToString();
                }
                SW.SWRowHeaderNocomp(GridPricePanelApproval);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            int Count = 0;
            int RowCount = GridPricePanelApproval.Rows.Count;
            int j = 0, i = 0;
            while (j < RowCount - 1)
            {
                if (Convert.ToBoolean(GridPricePanelApproval[j + 1, 6]) != true)
                {
                    Count = Count + 1;
                    j = j + 1;
                }
                else
                {
                    j = j + 1;
                }
            }
            if (RowCount != Count + 1)
            {
                while (i < RowCount - 1)
                {
                    if (Convert.ToBoolean(GridPricePanelApproval[i + 1, 6]) != true)
                    {
                        GridPricePanelApproval.Rows.Remove(GridPricePanelApproval.Rows[i + 1]);
                        RowCount = GridPricePanelApproval.Rows.Count;
                        SW.SWRowHeaderNocomp(GridPricePanelApproval);
                    }
                    else
                    {
                        i = i + 1;
                    }
                }
            }
            else
            {
                MessageBox.Show("Select Any one to Approval");
                GridPricePanelApproval.Col = 5;
                return;
            }
            if (BtnSubmit.Text == "&Approve")
            {
                StrAction = "Save";
                String Temp = "";
                //  Temp = SW.SWGetTblFldExa("Parent", "UserMenuDetailsSales", "Parent", "Item Approval", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                if (MdlAuto.StrUpate == "0")
                {
                    MessageBox.Show("Save Not Allowed", SW.strCompanyName);
                    return;
                }
                SW.SWTxtBoxReadOnlyFalse(this);
                BtnSubmit.Text = "&Approve";
                GridPricePanelApproval.Enabled = true;
                if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    DisplaySupPricePanelDetails();
                    BtnEnable();
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Subcon Pricepanel Approval");
                StrAction = "Cancel";
                BtnCancel.Text = "&Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GridPricePanelApproval.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                DisplaySupPricePanelDetails();
                BtnEnable();
            }
        }

        private void FrmSubPricePanelApproval_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            ChkSlAccQty.Focus();
            SW.SetFunctionalrights("Purchase", "Subcon Pricepanel Approval");
            StrAction = "Save";
            // SW.SWFormButtonStatus(this, "Save");
            BtnSubmit.Text = "&Approve";
            GridPricePanelApproval.Enabled = true;
            DisplaySupPricePanelDetails();
            Column checkboxCol = GridPricePanelApproval.Cols[Approval];
            checkboxCol.DataType = typeof(Boolean);
            checkboxCol.Width = 75;
            BtnEnable();
            groupBox1.Focus();
        }

        private void FrmSubPricePanelApproval_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void FrmSubPricePanelApproval_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.FormClosing(e);
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Subcon Pricepanel Approval");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
            BtnSubmit.Text = "&Approve";
            BtnCancel.Text = "&Cancel";
        }

        private void ChkSlAccQty_CheckedChanged_1(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GridPricePanelApproval.Rows.Count - 1; i++)
                {
                    GridPricePanelApproval.Cols[6].Caption = "Approval";
                    GridPricePanelApproval[i + 1, 6] = true;
                }
            }
            else
            {
                for (int i = 0; i < GridPricePanelApproval.Rows.Count - 1; i++)
                {
                    GridPricePanelApproval.Cols[6].Caption = "Approval";
                    GridPricePanelApproval[i + 1, 6] = false;
                    ChkSlAccQty.Checked = false;
                }
            }
        }

        private void ChkAppItem_CheckedChanged_1(object sender, EventArgs e)
        {
            if (ChkAppItem.Checked == true)
            {
                //BtnSubmit.Enabled = false;
                BtnSubmit.Hide();
                DisplayApprovalDetails();
            }
            else
            {
                //BtnSubmit.Enabled = true;
                BtnSubmit.Visible = true;
                DisplaySupPricePanelDetails();
                BtnEnable();
            }
        }

        private void GridPricePanelApproval_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GridPricePanelApproval.MouseRow > 0)
                {
                    int selectedRow = GridPricePanelApproval.Row;
                    if (selectedRow >= 1)
                    {
                        if (GridPricePanelApproval.ColSel == 5)
                        {
                            String Vendor = Convert.ToString(GridPricePanelApproval[selectedRow, 1]);
                            FrmSubconOprMap SCOpmap = new FrmSubconOprMap(Vendor);
                            SCOpmap.Dock = DockStyle.None;
                            SCOpmap.Location = new Point(1, 0);
                            SCOpmap.StartPosition = FormStartPosition.CenterParent;
                            SCOpmap.Show();
                            SCOpmap.call();
                            SCOpmap.BringToFront();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Vendor");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCApproval");
            FrmV.Show(this);
        }

        private void TxtVendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCApproval");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtVendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Vendor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCApproval");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GridPricePanelApproval.Rows.Count = 1;
            DataTable DT = BL.SubPricepanelApprovalSelect("Btnprocess",TxtVendorCode.Text);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridPricePanelApproval.Rows.Add();
                    GridPricePanelApproval[i + 1, 1] = DT.Rows[i]["SubContractCode"].ToString();
                    GridPricePanelApproval[i + 1, 2] = DT.Rows[i]["PartyName"].ToString();
                    GridPricePanelApproval[i + 1, 3] = DT.Rows[i]["RevNo"].ToString();
                    GridPricePanelApproval[i + 1, 4] = DT.Rows[i]["RevReason"].ToString();
                }
                SW.SWRowHeaderNocomp(GridPricePanelApproval);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtVendorCode.Clear();
            TxtVendorName.Clear();
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Vendor":
                        string str1 = "select distinct a.SubContractCode,b.PartyName from Tbl_SubOpMap a,Tbl_VendorHd b where a.SubContractCode=b.PartyCode and a.SubContractCode+convert(nvarchar(10),a.RevNo) Not in (Select VendorCode+convert(nvarchar(10),RevNo) from Tbl_PricePanelApproval where Flag='SubContractor') ";

                        SW1.SWComSearch(str1, "Vendor", "a.SubContractCode", "b.PartyName", this, "where", " Subcontractor Code", "Subcontractor Name", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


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
                    case "Vendor":
                        
                        TxtVendorCode.Text = FrmView.listvar;
                        TxtVendorName.Text = FrmView.ListSubVar;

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

    }
}

