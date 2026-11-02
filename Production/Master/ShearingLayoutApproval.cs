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
using System.Resources;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class ShearingLayoutApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();     
        Blayer BL = new Blayer();
        String StrAction, ErrorResult,Approveditem,ApproveditemUser;

        public ShearingLayoutApproval()
        {
            InitializeComponent();
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        private int Approval = 4;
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
       

        private void FrmVendorApproval_Load(object sender, EventArgs e)
        {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                new FormBorderizer(this.Controls);
                SW.SetFunctionalrights("Production", "ShearingLayoutApproval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GridVendorApproval.Enabled = true;               
                DisplayVendorDetails();
                //Column checkboxCol = GridVendorApproval.Cols[Approval];
                Column checkboxCol = GridVendorApproval.Cols[6];

                checkboxCol.DataType = typeof(Boolean);
                checkboxCol.Width = 75;
                //GrdVendorApproval.Columns[6].Visible = false;
                BtnEnable();
                new FormBorderizer(this.Controls);
                GrpBox2.Focus();
                //GridVendorApproval[0, 5] = "View";
                //GridVendorApproval[i + 1, 5] = "Select";
                //string Srevflag = "";
                //if (CmbPartyType.Tex.Checked == true)
                //{
                //    Srevflag = "1";
                //}
                //else
                //{
                //    Srevflag = "0";
                //}



        
        }
        private void BtnEnable()
        {
            if (GridVendorApproval.Rows.Count == 1)
            {
                BtnSubmit.Hide();
            }
            else
            {
                BtnSubmit.Visible = true;

            }

        }

        private void FrmVendorApproval_KeyPress(object sender, KeyPressEventArgs e)
        {
      
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
          }

        private void FrmVendorApproval_FormClosing(object sender, FormClosingEventArgs e)
        {
    
                SW.FormClosing(e);
                e.Cancel = true;
                SW.SetFunctionalrights("Production", "ShearingLayoutApproval");
                //SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
      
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
            DtData.Columns.Add(new DataColumn("Layoutno", typeof(String)));
            DtData.Columns.Add(new DataColumn("Approval", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            

            for (int i = 0; i < GridVendorApproval.Rows.Count ; i++)
            {
                String Approved = Convert.ToString(GridVendorApproval[i, 6]);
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
                    DRow["Layoutno"] = Convert.ToString(GridVendorApproval[i, 1]);
                    DRow["Approval"] = ChkApproved;
                    DRow["Remarks"] = Convert.ToString(GridVendorApproval[i, 8]);
                    DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["EntryDate"] = SW.SWDateNow().ToString();
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            DtInsert = BL.ShearingLayoutApproval(DtAllocate, "Insert", "");
          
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
                //                ApproveditemUser="";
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
                GridVendorApproval.Rows.Count = 1;   
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Production", "ShearingLayoutApproval");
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
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Purchase Team" + Environment.NewLine + "Maya Appliances Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "VENDOR APPROVAL ";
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
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Production Team" + Environment.NewLine + "Maya Appliances Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "VENDOR APPROVAL ";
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
 
                GridVendorApproval.Rows.Count = 1;
                DataTable DT = BL.VendorApprovalSelect("FillApprovedlayout", TxtvendorCode.Text);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridVendorApproval.Rows.Add();
                        GridVendorApproval[i + 1, 1] = DT.Rows[i]["LayoutNo"].ToString();
                        GridVendorApproval[i + 1, 2] = DT.Rows[i]["Description"].ToString();
                        GridVendorApproval[i + 1, 3] = DT.Rows[i]["ItemCode"].ToString();
                        GridVendorApproval[i + 1, 4] = DT.Rows[i]["ItemName"].ToString();

                        if (Convert.ToString(DT.Rows[i]["Approval"]) == "1")
                        {
                            GridVendorApproval.Cols[6].Caption = "Approval";
                            GridVendorApproval[i + 1, 6] = true;
                        }
                        else
                        {
                            GridVendorApproval.Cols[6].Caption = "Approval";
                            GridVendorApproval[i + 1, 6] = false;
                        }
                        GridVendorApproval[i + 1, 7] = "Select";
                        GridVendorApproval[i + 1, 8] = DT.Rows[i]["Remarks"].ToString();

                    }
                    SW.SWRowHeaderNocomp(GridVendorApproval);
                }
            
 
        }

        private void DisplayVendorDetails()
        {
                GridVendorApproval.Rows.Count = 1;
                DataTable DT = BL.VendorApprovalSelect("FillUnApprovelayout", TxtvendorCode.Text);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridVendorApproval.Rows.Add();
                        GridVendorApproval[i + 1, 1] = DT.Rows[i]["LayoutNo"].ToString();
                        GridVendorApproval[i + 1, 2] = DT.Rows[i]["Description"].ToString();
                        GridVendorApproval[i + 1, 3] = DT.Rows[i]["ItemCode"].ToString();
                        GridVendorApproval[i + 1, 4] = DT.Rows[i]["ItemName"].ToString();
                        //if (Convert.ToString(DT.Rows[i]["Approval"]) == "1")
                        //{
                        //    GridVendorApproval.Cols[6].Caption = "Approval";
                        //    GridVendorApproval[i + 1, 6] = true;
                        //}
                        //else
                        //{
                        //    GridVendorApproval.Cols[6].Caption = "Approval";
                        //    GridVendorApproval[i + 1, 6] = false;
                        //}
                        GridVendorApproval[i + 1, 7] = "Select";
                        GridVendorApproval[i + 1, 8] = DT.Rows[i]["Remarks"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GridVendorApproval);
                }

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            //for (int i = 0; i < GridVendorApproval.Rows.Count; i++)
            //{
            //    String Approved = Convert.ToString(GridVendorApproval[i, 4]);
            //    String ChkApproved;
            //    if (Approved == "False")
            //    {
            //        SW.C1RowDelete
            //       GridVendorApproval.row
                       
            //    }
            //    else
            //    {
            //        ChkApproved = "0";
            //    }                
            //}
            int Count = 0;
            int RowCount = GridVendorApproval.Rows.Count;
            int j = 0, i = 0;
            while (j < RowCount - 1)
            {
                if (Convert.ToBoolean(GridVendorApproval[j + 1, 6]) != true)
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
                    if (Convert.ToBoolean(GridVendorApproval[i + 1, 6]) != true)
                    {
                        GridVendorApproval.Rows.Remove(GridVendorApproval.Rows[i + 1]);
                        RowCount = GridVendorApproval.Rows.Count;
                        SW.SWRowHeaderNocomp(GridVendorApproval);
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
                GridVendorApproval.Col = 6;
                return;
            }

        
           
         
                if (BtnSubmit.Text == "&Approve")
                {
                    StrAction = "Save";
                    SW.SWTxtBoxReadOnlyFalse(this);
                    SW.SWFormButtonStatus(this, StrAction);
                    GridVendorApproval.Enabled = true;
                    if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        DisplayVendorDetails();
                        BtnEnable();

                    }
                }
            
           
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))

                {
                    SW.SetFunctionalrights("Production", "ShearingLayoutApproval");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GridVendorApproval.Rows.Count = 1;  
                    SW.SWCntrlsClear(this);
                    DisplayVendorDetails();
                    BtnEnable();
                }
            }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GridVendorApproval.Rows.Count - 1; i++)
                {
                    GridVendorApproval.Cols[6].Caption = "Approval";
                    GridVendorApproval[i + 1, 6] = true;
                }
            }
            else
            {
                for (int i = 0; i < GridVendorApproval.Rows.Count - 1; i++)
                {
                    GridVendorApproval.Cols[6].Caption = "Approval";
                    GridVendorApproval[i + 1, 6] = false;
                }
            }
        }

        private void ChkAppItem_CheckedChanged(object sender, EventArgs e)
        {
            

                if (ChkAppItem.Checked == true)
                {
                    //BtnSubmit.Enabled = false;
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
                    DisplayVendorDetails();
                    BtnEnable();
                    ChkSlAccQty.Checked = false;
                }
        
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            //GridVendorApproval.Rows.Count = 1;
            TxtvendorCode.Clear();
            TxtvendorName.Clear();
            ChkSlAccQty.Checked = false;
            ChkAppItem.Checked = false;
            DisplayVendorDetails();
        }

        private void TxtvendorCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("LayoutNO");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingLayoutApproval");
            FrmV.ShowDialog(this);
        }

        private void TxtvendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {

                Callsearch("LayoutNO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingLayoutApproval");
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

                Callsearch("LayoutNO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ShearingLayoutApproval");
                FrmV.ShowDialog(this);
                e.Handled = true;

            }
        }

        private void TxtvendorCode_Enter(object sender, EventArgs e)
        {

        }

        private void TxtvendorCode_Leave(object sender, EventArgs e)
        {

        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {

                case "LayoutNO":
                    if (ChkAppItem.Checked == false)
                    {
                        SW.SWComSearch("PurchaseCallSearch", "LayoutUnAppCallsearch", "LayoutNO", TxtvendorCode.Text, "", "", "", "", "", "", "", "");
                    }
                    else
                    {
                        SW.SWComSearch("PurchaseCallSearch", "LayoutAppCallsearch", "LayoutNO", TxtvendorCode.Text, "", "", "", "", "", "", "", "");
                    }
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "LayoutNO":
                    TxtvendorCode.Text = FrmViewNew.listvar;
                    TxtvendorName.Text = FrmViewNew.ListSubVar;


                    break;
            }
        }

        private void TxtvendorCode_TextChanged(object sender, EventArgs e)
        {
            if (ChkAppItem.Checked == false)
            {
                BtnSubmit.Visible = true;
                DisplayVendorDetails();
                BtnEnable();
                ChkSlAccQty.Checked = false;
            }
            else
            {
                BtnSubmit.Hide();
                DisplayApprovalDetails(); 
            }
        
        }

        private void GridVendorApproval_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GridVendorApproval.MouseRow > 0)
                {
                    int selectedRow = GridVendorApproval.Row;
                    if (selectedRow >= 1)
                    {
                       
                        if (GridVendorApproval.ColSel == 7)
                        {
                                MdlAuto.Vendor = 1;
                                String PartyCode = Convert.ToString(GridVendorApproval[selectedRow, 1]);
                                FrmShearingLayout Vend = new FrmShearingLayout(PartyCode);
                                Vend.Dock = DockStyle.None;
                                Vend.Location = new Point(1, 0);
                                Vend.StartPosition = FormStartPosition.CenterParent;
                                this.Close();
                                Vend.ShowDialog();
                                Vend.call();
                                Vend.BringToFront();
                                //DisplayWODetails();
                                //this.Close();

                        }
                           
                    }
                }         
            }
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       
       
    }
}
