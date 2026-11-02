using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Reflection;
using System.Resources;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class PricepanelApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, Approveditem, ApproveditemUser;
        private int Approval = 6;

        public PricepanelApproval()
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

        private void PricepanelApproval_Load(object sender, EventArgs e)
        {
            //SW.SWFormColor(this);
            //SW.SWLabelColor(this);
            SW.SetFunctionalrights("Purchase", "PricePanel Approval");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            StrAction = "Save";
            BtnSubmit.Text = "&Approve";
            ChkSlAccQty.Focus();
            //GridPricePanelApproval.Enabled = true;
            DisplaySupPricePanelDetails();
            Column checkboxCol = GridPricePanelApproval.Cols[Approval];
            checkboxCol.DataType = typeof(Boolean);
            checkboxCol.Width = 75;
            BtnEnable();
            groupBox1.Focus();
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

        private void PricepanelApproval_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void PricepanelApproval_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.FormClosing(e);
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "PricePanel Approval");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
            BtnSubmit.Text = "&Approve";
            BtnCancel.Text = "&Cancel";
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
                    Approveditem = Approveditem + " Supplier " + " " + (i + 1) + ":" + " " + Convert.ToString(GridPricePanelApproval[i, 1]) + "  " + "----> " + Convert.ToString(GridPricePanelApproval[i, 2]) + "  " + Environment.NewLine;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
            DtInsert = BL.SupPricepanelApproval(DtAllocate, "Insert", "");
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
                //    DtUser = BL.VendorApproval(DtAllocate, "UserId", "");
                //    if (DtUser.Rows.Count > 0)
                //    {
                //        for (int i = 0; i < DtUser.Rows.Count; i++)
                //        {
                //            String UserId = DtUser.Rows[i]["UserID"].ToString();
                //            if (UserId != "")
                //            {
                //                DataTable DtUser1 = new DataTable();
                //                DtUser1 = BL.VendorApproval(DtAllocate, "Mail", DtUser.Rows[i]["UserID"].ToString());
                //                ApproveditemUser = "";
                //                if (DtUser1.Rows.Count > 0)
                //                {
                //                    for (int k = 0; k < DtUser1.Rows.Count; k++)
                //                    {
                //                        ApproveditemUser = ApproveditemUser + " Vendor " + " " + (k + 1) + ":" + " " + DtUser1.Rows[k]["PartyCode"].ToString() + "  " + "----> " + DtUser1.Rows[k]["PartyName"].ToString() + "  " + "---->" + DtUser1.Rows[k]["PartyType"].ToString() + Environment.NewLine;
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
                SW.SetFunctionalrights("Purchase", "PricePanel Approval");
                StrAction = "Save";
                BtnSubmit.Text = "&Approve";
                DisplaySupPricePanelDetails();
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
            mail.Subject = "SUPPLIER PRICEPANEL APPROVAL ";
            mail.Body = Msg + Msg1 + Environment.NewLine + Msg3;
            //    mail.CC.Add("Vamsi.g@swottech.in");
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
            mail.Subject = "SUPPLIER PRICEPANEL APPROVAL ";
            mail.Body = Msg + Msg1 + Environment.NewLine + Msg3;
          //  mail.CC.Add("Vamsi.g@swottech.in");
            mail.CC.Add("Balaji.g@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("Balaji.g@swottech.in", "baji5517");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            //MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
       

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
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
                }
            }
        }

        private void ChkAppItem_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkAppItem.Checked == true)
            {
                TxtvendorCode.Clear();
                TxtvendorName.Clear();
                BtnSubmit.Hide();
                DisplayApprovalDetails();
            }
            else
            {
                TxtvendorCode.Clear();
                TxtvendorName.Clear();
                BtnSubmit.Visible = true;
                DisplaySupPricePanelDetails();
                BtnEnable();
                ChkSlAccQty.Checked = false;
            }
        }

        private void DisplayApprovalDetails()
        {
            GridPricePanelApproval.Rows.Count = 1;
            DataTable DT = BL.SupPricepanelApprovalSelect("FillApprovedSupApp",TxtvendorCode.Text);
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
            DataTable DT = BL.SupPricepanelApprovalSelect("FillUnApprovedSupApp", TxtvendorCode.Text);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridPricePanelApproval.Rows.Add();
                    GridPricePanelApproval[i + 1, 1] = DT.Rows[i]["SupplierCode"].ToString();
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
                GridPricePanelApproval.Col = 6;
                return;
            }
            if (BtnSubmit.Text == "&Approve")
            {
                StrAction = "Save";
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "UserMenuDetailsSales", "Parent", "Item Approval", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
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
                    MessageBox.Show("Save Not Alloewd", SW.strCompanyName);
                    return;
                }
                SW.SWTxtBoxReadOnlyFalse(this);
                //SW.SWFormButtonStatus(this, StrAction);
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
                SW.SetFunctionalrights("Purchase", "PricePanel Approval");
                StrAction = "Cancel";
                //SW.SWFormButtonStatus(this, StrAction);
                BtnCancel.Text = "&Cancel";
                GridPricePanelApproval.Rows.Count = 1;
                SW.SWCntrlsClear(this);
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
                            FrmVendorItemMap VendorItemmap = new FrmVendorItemMap(Vendor);
                            VendorItemmap.Dock = DockStyle.None;
                            VendorItemmap.Location = new Point(1, 0);
                            VendorItemmap.StartPosition = FormStartPosition.CenterParent;
                            VendorItemmap.Show();
                            VendorItemmap.call();
                            VendorItemmap.BringToFront();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtvendorCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Vendor");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PricePanelApproval");
            FrmV.ShowDialog(this);
        }

        private void TxtvendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {

                Callsearch("Vendor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PricePanelApproval");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtvendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                Callsearch("Vendor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PricePanelApproval");
                FrmV.ShowDialog(this);
                e.Handled = true;

            }
        }

        private void TxtvendorCode_Leave(object sender, EventArgs e)
        {
            label1.Visible = false;
        }

        private void TxtvendorCode_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }
        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {

                case "Vendor":
                    if (ChkAppItem.Checked == false)
                    {
                        SW.SWComSearch("PurchaseCallSearch", "PricePanelUnAppCallsearch", "Vendor", TxtvendorCode.Text, "", "", "", "", "", "", "", "");
                    }
                    else
                    {
                        SW.SWComSearch("PurchaseCallSearch", "PricePanelAppCallsearch", "Vendor", TxtvendorCode.Text, "", "", "", "", "", "", "", "");
                    }
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "Vendor":
                    TxtvendorCode.Text = FrmViewNew.listvar;
                    TxtvendorName.Text = FrmViewNew.ListSubVar;
                    break;
            }
        }

        private void TxtvendorCode_TextChanged(object sender, EventArgs e)
        {
            if (ChkAppItem.Checked == true)
            {
               
                BtnSubmit.Hide();
                DisplayApprovalDetails();
            }
            else
            {
               
                BtnSubmit.Visible = true;
                DisplaySupPricePanelDetails();
                BtnEnable();
                ChkSlAccQty.Checked = false;
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GridPricePanelApproval.Rows.Count = 1;
            TxtvendorCode.Clear();
            TxtvendorName.Clear();
            
        }

        private void GridPricePanelApproval_Click(object sender, EventArgs e)
        {

        }
    }
}
