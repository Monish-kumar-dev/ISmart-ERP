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
    public partial class FrmItemApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        SWOTCommon SW1 = new SWOTCommon();     
        Blayer BL = new Blayer();      
       // int Count = 0;
        String StrAction, ErrorResult, Approveditem, ApproveditemUser;
        // Grid Column No 
        private int Approval = 7;
        public FrmItemApproval()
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

        private void FrmItemApproval_Load(object sender, EventArgs e)
        {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SetFunctionalrights("Purchase", "Item Approval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GridItemApproval.Visible = true;               
                DisplayItemDetails();
                //Column checkboxCol = GridItemApproval.Cols[Approval];
                //checkboxCol.DataType = typeof(Boolean);
                //checkboxCol.Width = 75;
                BtnEnable();
                new FormBorderizer(this.Controls);
                GrpBox2.Focus();
                //timer1.Start();

        }
        private void BtnEnable()
        {
            if (GridItemApproval.Rows.Count == 1)
            {
                BtnSubmit.Hide();
            }
            else
            {
                BtnSubmit.Visible = true;

            }

        }
        private void FrmItemApproval_KeyPress(object sender, KeyPressEventArgs e)
        {

                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
        }

        private void FrmItemApproval_FormClosing(object sender, FormClosingEventArgs e)
        {
                SW.FormClosing(e);
                e.Cancel = true;
                SW.SetFunctionalrights("Purchase", "Item Approval");
                //SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
                //timer1.Stop();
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
            int j = 1;
            DtData.Columns.Add(new DataColumn("MainGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubGroupCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Approval", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
             
            for (int i = 0; i < GridItemApproval.Rows.Count ; i++)
            {
               // String Approved = Convert.ToString(GridItemApproval[i, 7]);
                String Approved1 = Convert.ToString(GridItemApproval[i, 12]);
                String ChkApproved;
                if ( Approved1 == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }

                //if (Approved1 == "True")
                //{
                //    ChkApproved = "1";
                //}
                //else
                //{
                //    ChkApproved = "0";
                //}

                if (ChkApproved == "1")
                {
                    DRow = DtData.NewRow();
                    DRow["MainGroupCode"] = Convert.ToString(GridItemApproval[i, 1]);
                    DRow["SubGroupCode"] = Convert.ToString(GridItemApproval[i, 3]);
                    DRow["ItemCode"] = Convert.ToString(GridItemApproval[i, 5]);
                    DRow["Approval"] = ChkApproved;
                    DRow["Remarks"] = Convert.ToString(GridItemApproval[i, 8]);
                    DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["EntryDate"] = SW.SWDateNow();
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    Approveditem = Approveditem + "Item " + " " + j + ":" + " " + Convert.ToString(GridItemApproval[i, 5]) + "  " + "----> " + Convert.ToString(GridItemApproval[i, 6]) + Environment.NewLine;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    j++;
                }
            }

            DtInsert = BL.ItemApproval(DtAllocate,"Insert","");
          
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
                //    DtUser = BL.ItemApproval(DtAllocate, "UserId", "");
                //    if (DtUser.Rows.Count > 0)
                //    {
                //        for (int i = 0; i < DtUser.Rows.Count; i++)
                //        {
                //            String UserId = DtUser.Rows[i]["UserID"].ToString();                         
                //            if(UserId!="")
                //            {                               
                //                DataTable DtUser1 = new DataTable();
                //                DtUser1 = BL.ItemApproval(DtAllocate, "Mail", DtUser.Rows[i]["UserID"].ToString());
                //                if (DtUser1.Rows.Count>0)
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
                //   MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //}
                GridItemApproval.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Item Approval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");                             
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }        
      

        private void ChkAppInd_CheckedChanged(object sender, EventArgs e)
        {
            Clear();
                if (ChkAppItem.Checked == true)
                {
                    //BtnSubmit.Enabled = false;
                    BtnSubmit.Hide();
                    DisplayAppDetails();                   
                   }
                else
                {
                   // BtnSubmit.Enabled = true;
                    BtnSubmit.Visible = true;
                    DisplayItemDetails();
                    ChkSlAccQty.Checked = false;
                }
         }

        private void DisplayAppDetails()
        {

                GridItemApproval.Rows.Count = 1;
                DataTable DT = BL.ItemApprovalSelect("FillApprovedItem","","","");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridItemApproval.Rows.Add();
                        GridItemApproval[i + 1, 1] = DT.Rows[i]["MainGroupCode"].ToString();
                        GridItemApproval[i + 1, 2] = DT.Rows[i]["MainGroupName"].ToString();
                        GridItemApproval[i + 1, 3] = DT.Rows[i]["SubGroupCode"].ToString();
                        GridItemApproval[i + 1, 4] = DT.Rows[i]["SubGroupName"].ToString();
                        GridItemApproval[i + 1, 5] = DT.Rows[i]["ItemCode"].ToString();
                        GridItemApproval[i + 1, 6] = DT.Rows[i]["ItemName"].ToString();
                        GridItemApproval[i + 1, 7] = DT.Rows[i]["CustomerPartNo"].ToString();
                        if (Convert.ToString(DT.Rows[i]["Approval"]) == "1")
                        {
                            GridItemApproval.Cols[12].Caption = "Approval";
                            GridItemApproval[i + 1, 12] = true;
                        }
                        else
                        {
                            GridItemApproval.Cols[12].Caption = "Approval";
                            GridItemApproval[i + 1, 12] = false;
                        }
                        GridItemApproval[i + 1, 9] = DT.Rows[i]["UserId"].ToString();
                        GridItemApproval[i + 1, 10] = DT.Rows[i]["EntryDate"].ToString();
                        GridItemApproval[i + 1, 13] = DT.Rows[i]["Remarks"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GridItemApproval);
                }
        }

        private void DisplayItemDetails()
        {
           
                GridItemApproval.Rows.Count = 1;
                DataTable DT = BL.ItemApprovalSelect("FillUnApprovedItem", "", "", "");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridItemApproval.Rows.Add();
                        GridItemApproval[i + 1, 1] = DT.Rows[i]["MainGroup"].ToString();
                        GridItemApproval[i + 1, 2] = DT.Rows[i]["MainGroupName"].ToString();
                        GridItemApproval[i + 1, 3] = DT.Rows[i]["SubGroup"].ToString();
                        GridItemApproval[i + 1, 4] = DT.Rows[i]["SubGroupName"].ToString();
                        GridItemApproval[i + 1, 5] = DT.Rows[i]["ItemCode"].ToString();
                        GridItemApproval[i + 1, 6] = DT.Rows[i]["ItemName"].ToString();
                        GridItemApproval[i + 1, 7] = DT.Rows[i]["CustomerPartNo"].ToString();
                        if (DT.Rows[i]["Reason"].ToString() == "")
                        {
                            GridItemApproval[i + 1, 13] = "";
                        }
                        else
                        {
                            GridItemApproval[i + 1, 13] = DT.Rows[i]["Reason"].ToString();
                        }
                        GridItemApproval[i + 1, 9] = DT.Rows[i]["UserId"].ToString();
                        if (DT.Rows[i]["EntryDate"].ToString() == "")
                        {
                            GridItemApproval[i + 1, 10] = "";
                        }
                        else
                        {
                            GridItemApproval[i + 1, 10] = Convert.ToDateTime(DT.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }
                    }
                    SW.SWRowHeaderNocomp(GridItemApproval);
                }
            }
        

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
         
            int Count = 0;
            int RowCount = GridItemApproval.Rows.Count;
            int j = 0, i = 0;
            while (j < RowCount - 1)
            {

                if (Convert.ToBoolean(GridItemApproval[j + 1, 12]) != true)
                    {
                        Count = Count + 1;
                        j = j + 1;
                    }


                //else if (Convert.ToBoolean(GridItemApproval[j + 1, 11]) != true)
                //{
                //    Count = Count + 1;
                //    j = j + 1;
                //}
                    else
                    {
                        j = j + 1;
                    }
               
            }
            if (RowCount != Count + 1)
            {
                while (i < RowCount - 1)
                {
                    //if (Convert.ToBoolean(GridItemApproval[i + 1, 7]) != true)
                    //{
                    //    GridItemApproval.Rows.Remove(GridItemApproval.Rows[i + 1]);
                    //    RowCount = GridItemApproval.Rows.Count;
                    //    SW.SWRowHeaderNocomp(GridItemApproval);
                    //}
                    if (Convert.ToBoolean(GridItemApproval[i + 1, 12]) != true)
                    {
                        GridItemApproval.Rows.Remove(GridItemApproval.Rows[i + 1]);
                        RowCount = GridItemApproval.Rows.Count;
                        SW.SWRowHeaderNocomp(GridItemApproval);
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
                GridItemApproval.Col = 12;
                return;
            }
                  if (BtnSubmit.Text == "&Approve")
                  {
                      StrAction = "Save";

                      SW.SWTxtBoxReadOnlyFalse(this);
                      SW.SWFormButtonStatus(this, StrAction);
                      GridItemApproval.Enabled = true;
                      if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                      {
                          ChangeRecord(StrAction);
                          DisplayItemDetails();
                          BtnEnable();
                      }
                  }
              
              else
              {
                  MessageBox.Show("Select Any one to Approval");
              }
               Clear();

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Purchase", "Item Approval");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GridItemApproval.Rows.Count = 1; 
                    SW.SWCntrlsClear(this);                                
                    DisplayItemDetails();
                    BtnEnable();
                }
                Clear();
        }
        private void Clear()
        {
            TxtMaincode.Clear();
            txtMainName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtSubCode.Clear();
            TxtSubName.Clear();
        }
        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            Clear();

            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 1; i < GridItemApproval.Rows.Count ; i++)
                {
                    GridItemApproval.Cols[12].Caption = "Approval";
                    GridItemApproval[i,12] = true;
                }
            }
            else
            {
                for (int i = 1; i < GridItemApproval.Rows.Count ; i++)
                {
                    GridItemApproval.Cols[12].Caption = "Approval";
                    GridItemApproval[i, 12] = false;
                    

                }
            }
        }

        private void GridItemApproval_Click(object sender, EventArgs e)
        {

        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ItemCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemApproval");
            FrmV.Show(this);
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemApproval");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemApproval");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void txtMainName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Main");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemApproval");
            FrmV.Show(this);
        }

        private void txtMainName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Main");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemApproval");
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

        private void txtMainName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Main");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemApproval");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSubName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Sub");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemApproval");
            FrmV.Show(this);
        }

        private void TxtSubName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Sub");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemApproval");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSubName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Sub");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemApproval");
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GridItemApproval.Rows.Count = 1;
            DataTable DT = BL.ItemApprovalSelect("BtnProcess", TxtItemCode.Text, TxtMaincode.Text, TxtSubCode.Text);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridItemApproval.Rows.Add();
                        GridItemApproval[i + 1, 1] = DT.Rows[i]["MainGroup"].ToString();
                        GridItemApproval[i + 1, 2] = DT.Rows[i]["MainGroupName"].ToString();
                        GridItemApproval[i + 1, 3] = DT.Rows[i]["SubGroup"].ToString();
                        GridItemApproval[i + 1, 4] = DT.Rows[i]["SubGroupName"].ToString();
                        GridItemApproval[i + 1, 5] = DT.Rows[i]["ItemCode"].ToString();
                        GridItemApproval[i + 1, 6] = DT.Rows[i]["ItemName"].ToString();
                        GridItemApproval[i + 1, 7] = DT.Rows[i]["CustomerPartNo"].ToString();
                        if (DT.Rows[i]["Reason"].ToString() == "")
                        {
                            GridItemApproval[i + 1, 13] = "";
                        }
                        else
                        {
                            GridItemApproval[i + 1, 13] = DT.Rows[i]["Reason"].ToString();
                        }
                        GridItemApproval[i + 1, 9] = DT.Rows[i]["UserId"].ToString();
                        if (DT.Rows[i]["EntryDate"].ToString() == "")
                        {
                            GridItemApproval[i + 1, 10] = "";
                        }
                        else
                        {
                            GridItemApproval[i + 1, 10] = Convert.ToDateTime(DT.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }
                    }
                    SW.SWRowHeaderNocomp(GridItemApproval);
                }

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ItemCode":
                        string str1 = "select Distinct A.ItemCode,A.ItemName,A.CustomerPartNo,A.Make From Tbl_ItemHd A,Tbl_MainGroup B, Tbl_ItemSubGroup C where A.MainGroup = B.MainGroupCode and A.SubGroup = C.SubGroupCode  and B.MainGroupCode=C.MainGroupCode and (A.Approval is null or A.Approval=0)";

                        if (TxtItemCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "A.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtMaincode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.MainGroup=" + "'" + TxtMaincode.Text + "'";
                        }

                        if (TxtSubCode.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.SubGroup=" + "'" + TxtSubCode.Text + "'";
                        }

                        SW1.SWComSearch(str1, "ItemCode", "a.ItemCode", "a.ItemName", this, "where", " Item Code", "Item Name", "desc", "a.CustomerPartNo", "Customer PartNo", "a.Make", "Make", "", "", "", "", "", "", "", 0, "");


                        break;
                    case "Main":
                        string str2 = "select Distinct A.MainGroup,b.MainGroupName From Tbl_ItemHd A,Tbl_MainGroup B, Tbl_ItemSubGroup C where A.MainGroup = B.MainGroupCode and A.SubGroup = C.SubGroupCode  and B.MainGroupCode=C.MainGroupCode and (A.Approval is null or A.Approval=0)";

                        if (TxtItemCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "A.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtMaincode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.MainGroup=" + "'" + TxtMaincode.Text + "'";
                        }

                        if (TxtSubCode.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.SubGroup=" + "'" + TxtSubCode.Text + "'";
                        }

                        SW1.SWComSearch(str2, "Main", "a.MainGroup", "b.MainGroupName", this, "where", " MainGroup Code", "MainGroup Name", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        break;
                    case "Sub":
                        string str3 = "select Distinct A.SubGroup,c.SubGroupName From Tbl_ItemHd A,Tbl_MainGroup B, Tbl_ItemSubGroup C where A.MainGroup = B.MainGroupCode and A.SubGroup = C.SubGroupCode  and B.MainGroupCode=C.MainGroupCode and (A.Approval is null or A.Approval=0)";

                        if (TxtItemCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "A.ItemCode=" + "'" + TxtItemCode.Text + "'";
                        }
                        if (TxtMaincode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.MainGroup=" + "'" + TxtMaincode.Text + "'";
                        }

                        if (TxtSubCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.SubGroup=" + "'" + TxtSubCode.Text + "'";
                        }

                        SW1.SWComSearch(str3, "Sub", "a.SubGroup", "C.SubGroupName", this, "where", "SubGroup Code", "SubGroup Name", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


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
                    case "Main":
                        TxtMaincode.Text = FrmView.listvar;
                        txtMainName.Text = FrmView.ListSubVar;
                    
                        break;
                    case "Sub":
                        TxtSubCode.Text = FrmView.listvar;
                        TxtSubName.Text = FrmView.ListSubVar;
                   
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            Clear();
            DisplayItemDetails();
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
            mail.Subject = "ITEM APPROVAL ";
            mail.Body = Msg + Msg1 + Environment.NewLine + Msg3;
            //mail.CC.Add("Vamsi.g@swottech.in");
            mail.CC.Add("Balaji.g@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("Balaji.g@swottech.in", "baji5517");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            //MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        }
        private void LoadReport1( string mailif)
        {

            string ToEmail = mailif;
            string FromEmail = "Balaji.g@swottech.in";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Item are approved" + Environment.NewLine;
            string Msg1 = Environment.NewLine + ApproveditemUser;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "PURCHASE TEAM" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "ITEM APPROVAL ";
            mail.Body = Msg + Msg1 + Environment.NewLine + Msg3;
            //mail.CC.Add("Vamsi.g@swottech.in");
            mail.CC.Add("Balaji.g@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("Balaji.g@swottech.in", "baji5517");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            //MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void GridItemApproval_MouseClick(object sender, MouseEventArgs e)
        {
            if (GridItemApproval.MouseRow > 0)
            {
                int selectedRow = GridItemApproval.Row;
                if (selectedRow >= 1)
                {
                    if (GridItemApproval.ColSel == 11)
                    {
                        String Itemcode = Convert.ToString(GridItemApproval[selectedRow, 5]);

                        FrmItemDetails Item = new FrmItemDetails(Itemcode);
                        Item.Dock = DockStyle.None;
                        Item.Location = new Point(1, 0);
                        Item.StartPosition = FormStartPosition.CenterParent;
                        this.Close();
                        Item.ShowDialog();
                        Item.BringToFront();
                        DisplayItemDetails();
                        MdlAuto.ItemApproval = 1;
                        

                    }
                }
            }
            //this.Close();
            //DisplayItemDetails();

        }

        //private void timer1_Tick(object sender, EventArgs e)
        //{
        //    DisplayItemDetails();
        //}
    }
}
