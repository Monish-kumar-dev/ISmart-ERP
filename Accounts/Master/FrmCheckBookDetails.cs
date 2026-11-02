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

namespace SWOT_MFG
{
    public partial class FrmCheckBookDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();     
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntIncNo;
      
        bool ChkFlag = true;

        DataTable dt = new DataTable();

        SqlConnection con;
       
       

        public FrmCheckBookDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

        private void CodeGen()
        {
            IntIncNo = SW.SWGetMaxCode("Tbl_CheckBookDetailsHd", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtSlNo.Text = "" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
            TxtDte.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;
            TxtCheckBookNo.Text = IntIncNo.ToString();
        }

        private void FrmOverTimeRequest_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdChkBookDet);
                SW.SWRowHeaderNo(GrdChkBookDet);
                SW.SetFunctionalrights("Accounts", "Cheque Book");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP2.Enabled = true;
                CodeGen();
                //FillGrid();
                //***Auto Complete
                //DataTable DtSelect = new DataTable();
                //DtSelect = BL.SelectCheckBookDetails("", "StartAutoComplete","");
                //SW.SWSetAutoCompleteTextBox(TxtStartingNo, DtSelect);
                //DtSelect = BL.SelectCheckBookDetails("", "EndAutoComplete","");
                //SW.SWSetAutoCompleteTextBox(TxtEndNo, DtSelect);
                Column checkboxCol = GrdflxCheck.Cols[2];
                checkboxCol.DataType = typeof(Boolean);
                checkboxCol.Width = 120;

                //*****//
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOverTimeRequest_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmOverTimeRequest_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SetFunctionalrights("Accounts", "Cheque Book");
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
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
                InsertOT(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertOT(StrFlagtype);
            }
        }

        private void InsertOT(String Type)
        {
            if (Type == "Insert")
            {
                //CodeGen();
            }
            DataTable dt = new DataTable();
            int Selectedrow = GrdflxCheck.Row;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SerialNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Date", typeof(String)));
            DtData.Columns.Add(new DataColumn("Accyear", typeof(String)));
            DtData.Columns.Add(new DataColumn("IncNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("BankName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Code", typeof(String)));
            DtData.Columns.Add(new DataColumn("ChequeBookNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("StartingNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("EndingNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("ChequeCancel", typeof(int)));
            DtData.Columns.Add(new DataColumn("Reason", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < GrdflxCheck.Rows.Count - 1; i++)
            {
                String ChequeCancel = Convert.ToString(GrdflxCheck[i + 1, 2]);
                String ChkApproved;
                if (ChequeCancel == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }
               
                  DRow = DtData.NewRow();
                  DRow["SerialNo"] = Convert.ToString(TxtSlNo.Text + '/' + TxtAccountYear.Text);
                  DRow["Date"] = Convert.ToString(TxtDte.Text);
                  DRow["Accyear"] = Convert.ToString(TxtAccountYear.Text);
                  DRow["IncNo"] = Convert.ToInt16(TxtSlNo.Text);
                  DRow["BankName"] = Convert.ToString(TxtBankName.Text);
                  DRow["Code"] = Convert.ToString(TxtCode.Text);
                  DRow["StartingNo"] = Convert.ToString(TxtStartingNo.Text);
                  DRow["EndingNo"] = Convert.ToString(TxtEndNo.Text);
                  DRow["ChequeBookNo"] = Convert.ToString(GrdflxCheck[i + 1, 1]);
                  DRow["ChequeCancel"] = ChkApproved;
                  DRow["Reason"] = Convert.ToString(GrdflxCheck[i + 1, 3]);
                  DRow["UserId"] = MdlAuto.StrUserName;
                  DRow["EntryDate"] = SW.SWDateNow().ToString();
                  DRow["SINO"] = Convert.ToInt32(i + 1);
                  DtData.Rows.Add(DRow);
                  DtAllocate = DtData;
              
            }

            dt = BL.CheckBookDetails(DtAllocate, Type,Convert.ToString(TxtSlNo.Text + '/' + TxtAccountYear.Text));

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdflxCheck.Rows.Count = 1;
                Column checkboxCol = GrdflxCheck.Cols[2];
                checkboxCol.DataType = typeof(Boolean);
                checkboxCol.Width = 120;
                SW.SetFunctionalrights("Accounts", "Cheque Book");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP2.Enabled = true;
                CodeGen();
                TxtOTDate.Focus();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectCheckBookDetails("", "StartAutoComplete", "");
                SW.SWSetAutoCompleteTextBox(TxtStartingNo, DtSelect);
                DtSelect = BL.SelectCheckBookDetails("", "EndAutoComplete", "");
                SW.SWSetAutoCompleteTextBox(TxtEndNo, DtSelect);
                //*****//
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";

                    //int a = 0;
                    //DataTable dt = new DataTable();
                    //dt = BL.SelectCheckBookDetails1(TxtCode.Text, TxtStartingNo.Text, TxtEndNo.Text, "Submit");

                    //if (dt.Rows.Count > 0)
                    //{
                    //    a = Convert.ToInt32(dt.Rows[0][0].ToString());
                    //}
                    //if (a > 0)
                    //{
                    //    MessageBox.Show("Cheque No Used", CompanyName);
                    //    return;
                    //}
                }
                if (checkcheque() == false)
                {
                    return;
                }

                if (SW.ValidateForm(this))
                {
                    if ((SW.SWFlxGridValidate(GrdflxCheck)))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Accounts", "Cheque Book");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdflxCheck.Rows.Count = 1;
                    Column checkboxCol = GrdflxCheck.Cols[2];
                    checkboxCol.DataType = typeof(Boolean);
                    checkboxCol.Width = 120;
                    StrAction = "Save";
                    DTP2.Enabled = true;
                    CodeGen();
                    TxtOTDate.Focus();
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
                case "CheckBookDetails":
                    SW.SWComSearch("Select distinct serielNo,Date,BankName,startingNo,EndingNo From Tbl_CheckBookDetailsHd where AccountYear='" + MdlAuto.StrAccYear + "' ", "CheckBookDetails", "serielNo", "Date", this, "where", "seriel No", "Date", "Desc", "BankName", "Bank Name", "StartingNo", "Starting No", "EndingNo", "Ending No", "", "", "", "", "", 0, "");
                    break;
                case "Account":
                    SW.SWComSearch("Select distinct AccCode,AccName From Tbl_CashBank WHERE Account='Bank A/C'", "Account", "AccCode", "AccName", this, "where", "Acc Code", "Acc Name", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CheckBookDetails":
                    TxtSSerielNo.Text = FrmView.listvar;
                    break;
                case "Account":
                    TxtBankName.Text = FrmView.ListSubVar;
                    TxtCode.Text = FrmView.listvar;
                    break;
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
          
        }

      
        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtDt.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (TxtDt.Text.Length == 10)
            //            {
            //                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            //                String StrSql = "";
            //                con = SW.SwotConnection();
            //                con.Open();
            //                if (TxtSSerielNo.Text == "")
            //                {
            //                    StrSql = "Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where RequestDate Between Convert(datetime,'" + TxtDt.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "'";
            //                }
            //                else if (TxtSSerielNo.Text != "")
            //                {
            //                    StrSql = "Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where RequestDate Between Convert(datetime,'" + TxtDt.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and OTFormNo='" + TxtSSerielNo.Text + "' and EmployeeCode='" + EmployeeCode + "'";
            //                }
            //                cmd = new SqlCommand(StrSql, con);
            //                TheReader = cmd.ExecuteReader();
            //                int row = 0;
            //                GrdChkBookDet.Rows.Clear();
            //                if (TheReader.HasRows)
            //                {
            //                    while (TheReader.Read())
            //                    {
            //                        GrdChkBookDet.Rows.Add();
            //                        GrdChkBookDet.Rows[row].Cells[0].Value = TheReader["OTFormNo"].ToString();
            //                        GrdChkBookDet.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["RequestDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdChkBookDet.Rows[row].Cells[2].Value = Convert.ToDateTime(TheReader["OTDate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdChkBookDet.Rows[row].Cells[3].Value = TheReader["HoursWorked"].ToString();
            //                        row += 1;
            //                    }
            //                }
            //            }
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
            //finally
            //{
            //    TheReader.Close();
            //    con.Close();
            //}
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
           
        }


        //private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        if (TxtDt.Text != "")
        //        {
        //            int keyascii = 0;
        //            keyascii = Convert.ToInt32(e.KeyChar);
        //            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
        //            {
        //                if (SW.SWDateChar(keyascii) != 0)
        //                {
        //                    SW.SWDate(keyascii, TxtTo);
        //                    e.Handled = true;
        //                }
        //                else
        //                {
        //                    e.Handled = true;
        //                }
        //            }
        //            else
        //            {
        //                e.Handled = false;
        //            }
        //        }
        //        else
        //        {
        //            MessageBox.Show("Enter From Date", SW.strCompanyName);
        //            TxtDt.Focus();
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

 
        //private void TxtTo_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtDt.Text != "")
        //        {
        //            if (TxtTo.Text != "")
        //            {
        //                if (TxtTo.Text.Length == 10)
        //                {
        //                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
        //                    String StrSql = "";
        //                    con = SW.SwotConnection();
        //                    con.Open();
        //                    if (TxtSSerielNo.Text == "")
        //                    {
        //                        StrSql = "Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where RequestDate Between Convert(datetime,'" + TxtDt.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and EmployeeCode='" + EmployeeCode + "'";
        //                    }
        //                    else if (TxtSSerielNo.Text != "")
        //                    {
        //                        StrSql = "Select Distinct OTFormNo,RequestDate,OTDate,HoursWorked From Tbl_OTRequest Where RequestDate Between Convert(datetime,'" + TxtDt.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and OTFormNo='" + TxtSSerielNo.Text + "' and EmployeeCode='" + EmployeeCode + "'";
        //                    }
        //                    cmd = new SqlCommand(StrSql, con);
        //                    TheReader = cmd.ExecuteReader();
        //                    int row = 0;
        //                    GrdChkBookDet.Rows.Clear();
        //                    if (TheReader.HasRows)
        //                    {
        //                        while (TheReader.Read())
        //                        {
        //                            GrdChkBookDet.Rows.Add();
        //                            GrdChkBookDet.Rows[row].Cells[0].Value = TheReader["OTFormNo"].ToString();
        //                            GrdChkBookDet.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["RequestDate"].ToString()).ToString("dd/MM/yyyy");
        //                            GrdChkBookDet.Rows[row].Cells[2].Value = Convert.ToDateTime(TheReader["OTDate"].ToString()).ToString("dd/MM/yyyy");
        //                            GrdChkBookDet.Rows[row].Cells[3].Value = TheReader["HoursWorked"].ToString();
        //                            row += 1;
        //                        }
        //                    }
        //                }
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //    finally
        //    {
        //        TheReader.Close();
        //        con.Close();
        //    }
        //}

        private void DTP4_Validated(object sender, EventArgs e)
        {
          
              
        }

        private void TxtSResignationNo_Enter(object sender, EventArgs e)
        {
            try
            {
                //if (TxtTo.Text != "")
                //{
                //    if (TxtDt.Text == "")
                //    {
                //        TxtTo.Text = "";
                //    }
                //}
                SW.VisibleF1Hlp(TxtSSerielNo, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSResignationNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CheckBookDetails");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckBookDetails");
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

        private void TxtSResignationNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CheckBookDetails");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckBookDetails");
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

        private void TxtSResignationNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSResignationNo_TextChanged(object sender, EventArgs e)
        {

            try
            {
                if (TxtSSerielNo.Text != "")
                {
                   
                    DataTable dt = new DataTable();
                    dt = BL.SelectCheckBookDetails(TxtSSerielNo.Text, "textchanged", "");
                    //GrdChkBookDet.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {

                        GrdChkBookDet.AutoGenerateColumns = false;
                        GrdChkBookDet.DataSource = dt;
                        SW.SWRowHeaderNo(GrdChkBookDet);

                       /* for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdChkBookDet.Rows.Add();
                            GrdChkBookDet.Rows[i].Cells[0].Value = dt.Rows[i]["SerielNo"].ToString();
                            GrdChkBookDet.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["Date"]).ToString("dd/MM/yyyy");
                            GrdChkBookDet.Rows[i].Cells[2].Value = dt.Rows[i]["BankName"].ToString();
                            GrdChkBookDet.Rows[i].Cells[3].Value = dt.Rows[i]["Code"].ToString();
                            //GrdChkBookDet.Rows[i].Cells[4].Value = dt.Rows[i]["CheckBookNo"].ToString();
                            GrdChkBookDet.Rows[i].Cells[5].Value = dt.Rows[i]["StartingNo"].ToString();
                            GrdChkBookDet.Rows[i].Cells[6].Value = dt.Rows[i]["EndingNo"].ToString();
                        }*/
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
        
    

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCheckBookDetails_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdChkBookDet.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdChkBookDet.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Accounts", "Cheque Book");
                        //FrmCheckBookDetails_Activated("", e);
                        StrAction = "Update";
                        string Check = Convert.ToString(GrdChkBookDet.CurrentRow.Cells[0].Value);
                        string[] CheckBookDetails;
                        CheckBookDetails = Check.Split("/".ToCharArray());
                        TxtSlNo.Text = CheckBookDetails[0];
                        TxtAccountYear.Text = CheckBookDetails[1];
                        TxtDte.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
                        TxtBankName.Text = Convert.ToString(GrdChkBookDet.CurrentRow.Cells[2].Value);
                        TxtCode.Text = Convert.ToString(GrdChkBookDet.CurrentRow.Cells[3].Value);
                        TxtStartingNo.Text = Convert.ToString(GrdChkBookDet.CurrentRow.Cells[5].Value);
                        TxtEndNo.Text = Convert.ToString(GrdChkBookDet.CurrentRow.Cells[6].Value);
                        DisplayHeaderTable(Convert.ToString(GrdChkBookDet.CurrentRow.Cells[0].Value), "SelectHd");
                        TpOverTimeForm.SelectedTab = Add;
                        TxtSlNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                        DTP2.Enabled = false;
                    }
                    else if (GrdChkBookDet.CurrentCell.ColumnIndex == 8)
                    {
                        SW.SetFunctionalrights("Accounts", "Cheque Book");
                        //FrmCheckBookDetails_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }

                        //int a = 0;

                        //DataTable dt = new DataTable();
                        //dt = BL.SelectCheckBookDetails1(Convert.ToString(GrdChkBookDet.CurrentRow.Cells[3].Value), Convert.ToString(GrdChkBookDet.CurrentRow.Cells[5].Value), Convert.ToString(GrdChkBookDet.CurrentRow.Cells[6].Value), "Submit");
                        //if (dt.Rows.Count > 0)
                        //{
                        //    a = Convert.ToInt16(dt.Rows[0][0].ToString());
                        //}
                        //if (a > 0)
                        //{
                        //    MessageBox.Show("Cheque No Used", CompanyName);
                        //    return;
                        //}
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectCheckBookDetails(Convert.ToString(GrdChkBookDet.CurrentRow.Cells[0].Value), "Delete","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                //***Auto Complete
                                DataTable DtSelect = new DataTable();
                                DtSelect = BL.SelectCheckBookDetails("", "StartAutoComplete", "");
                                SW.SWSetAutoCompleteTextBox(TxtStartingNo, DtSelect);
                                DtSelect = BL.SelectCheckBookDetails("", "EndAutoComplete", "");
                                SW.SWSetAutoCompleteTextBox(TxtEndNo, DtSelect);
                                //*****//
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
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

        private void GrdResignationForm_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdChkBookDet);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdResignationForm_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdChkBookDet);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpResignationForm_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpOverTimeForm.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                        //AutoSupplierCode();
                        CodeGen();
                    }
                }
                if (TpOverTimeForm.SelectedTab.Text == "Edit")
                {
                   
                    //SW.SWCntrlsClear(this);
                    
                    //GrdChkBookDet.Rows.Clear();
                    SW.SetFunctionalrights("Accounts", "Cheque Book");
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        
                       CodeGen();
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

        private void FillGrid()
        {
            //String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
          //  GrdChkBookDet.Rows.Clear();
            con = SW.SwotConnection();
            DataTable dt = new DataTable();
            dt = BL.SelectCheckBookDetails("", "FillGrid", MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {

                GrdChkBookDet.AutoGenerateColumns = false;
                GrdChkBookDet.DataSource = dt;
                SW.SWRowHeaderNo(GrdChkBookDet);
            }
            else
            {
                GrdChkBookDet.AutoGenerateColumns = false;
                GrdChkBookDet.DataSource = dt;
                GrdChkBookDet.Refresh();
            }
               /* for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdChkBookDet.Rows.Add();
                    GrdChkBookDet.Rows[i].Cells[0].Value = dt.Rows[i]["SerielNo"].ToString();
                    GrdChkBookDet.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["Date"]).ToString("dd/MM/yyyy");
                    GrdChkBookDet.Rows[i].Cells[2].Value = dt.Rows[i]["BankName"].ToString();
                    GrdChkBookDet.Rows[i].Cells[3].Value = dt.Rows[i]["Code"].ToString();
                    //GrdChkBookDet.Rows[i].Cells[4].Value = dt.Rows[i]["CheckBookNo"].ToString();
                    GrdChkBookDet.Rows[i].Cells[5].Value = dt.Rows[i]["StartingNo"].ToString();
                    GrdChkBookDet.Rows[i].Cells[6].Value = dt.Rows[i]["EndingNo"].ToString();
                }*/
            
        }


        private void FillGrid1()
        {
           
            con = SW.SwotConnection();
            DataTable dt = new DataTable();
            dt = BL.SelectCheckBookDetails("", "ShowAll", MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                GrdChkBookDet.AutoGenerateColumns = false;
                GrdChkBookDet.DataSource = dt;
                SW.SWRowHeaderNo(GrdChkBookDet);

            }
            else
            {
                GrdChkBookDet.AutoGenerateColumns = false;
                GrdChkBookDet.DataSource = dt;
                GrdChkBookDet.Refresh();
            }
        }

        public void DisplayHeaderTable(String SerielNo, String Type)
        {
            //con = SW.SwotConnection();
            //con.Open();
            GrdflxCheck.Rows.Count = 1;
            DataTable DT = new DataTable();
            DT = BL.SelectCheckBookDetails(SerielNo, "SelectHd", "");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdflxCheck.Rows.Add();
                    GrdflxCheck[i + 1, 1] = DT.Rows[i]["CheckBookNo"].ToString();
                    if (Convert.ToString(DT.Rows[i]["ChequeCancel"]) == "1")
                    {
                        GrdflxCheck[i + 1, 2] = true;
                    }
                    else
                    {
                        GrdflxCheck[i + 1, 2] = false;
                    }

                    GrdflxCheck[i + 1, 3] = DT.Rows[i]["Reason"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdflxCheck);
            }
        }

        private void TxtOTDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS1, LblDate, 0);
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

        private void TxtOTDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtOTDate);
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

        private void TxtOTDate_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblDate.Visible = false;
            //    if (TxtOTDate.Text != "")
            //    {
            //        if (TxtOTDate.Text.Length < 10)
            //        {
            //            SW.IsDate(TxtOTDate.Text);
            //            TxtOTDate.Clear();
            //            TxtOTDate.Focus();
            //        }
            //        int Count = 0;
            //        con = SW.SwotConnection();
            //        con.Open();
            //        cmd = new SqlCommand("Select COUNT(*) COUNT From Tbl_DailyTimeSheetHt Where EntryDate='" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "'", con);
            //        TheReader = cmd.ExecuteReader();
            //        while (TheReader.Read())
            //        {
            //            if (TheReader["COUNT"] == DBNull.Value)
            //            {
            //                Count = 0;
            //            }
            //            else
            //            {
            //                Count = Convert.ToInt32(TheReader["COUNT"].ToString());
            //            }
            //        }
            //        TheReader.Close();
            //        con.Close();
            //        if (Count < 1)
            //        {
            //            MessageBox.Show("Time Sheet not allow for this date", CompanyName);
            //            TxtOTDate.Clear();
            //            TxtOTDate.Focus();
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtOTDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
            //try
            //{
            //    if (TxtOTDate.Text != "" && TxtOTDate.Text.Length == 10)
            //    {
            //        int Count = 0;
            //        con = SW.SwotConnection();
            //        con.Open();
            //        cmd = new SqlCommand("Select COUNT(*) COUNT From Tbl_DailyTimeSheetHt Where EntryDate='" + Convert.ToDateTime(TxtOTDate.Text).ToString("dd/MMM/yyyy") + "'", con);
            //        TheReader = cmd.ExecuteReader();
            //        while (TheReader.Read())
            //        {
            //            if (TheReader["COUNT"] == DBNull.Value)
            //            {
            //                Count = 0;
            //            }
            //            else
            //            {
            //                Count = Convert.ToInt32(TheReader["COUNT"].ToString());
            //            }
            //        }
            //        TheReader.Close();
            //        con.Close();
            //        if (Count < 1)
            //        {
            //            MessageBox.Show("Time Sheet not allow for this date", CompanyName);
            //            TxtOTDate.Clear();
            //            TxtOTDate.Focus();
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

        private void TxtHoursWorked_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtStartingNo.Text, e);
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
            
        }

        private void CmbCompansationType_SelectedIndexChanged(object sender, EventArgs e)
        {
           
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

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
            try
            {

                {
                    if (TxtDte.Text != "")
                    {
                        //    if (TxtToDate.Text != "")
                        //    {
                        //       if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                        //        {
                        //TxtDte.Text = "";
                        //TxtDte.Focus();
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

        private void TxtBankName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckBookDetails");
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

        private void TxtBankName_Enter(object sender, EventArgs e)
        {
            try
            {
                //if (TxtTo.Text != "")
                //{
                //    if (TxtDt.Text == "")
                //    {
                //        TxtTo.Text = "";
                //    }
                //}
                SW.VisibleF1Hlp(label4, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBankName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBankName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckBookDetails");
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

        private void TxtBankName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckBookDetails");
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

        private void DTP2_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {

                {
                    TxtDte.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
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

        private void TxtCheckBookNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtCheckBookNo.Text, e);
        }

        private void TxtEndNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtEndNo.Text, e);
        }

        private void TxtStartingNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtStartingNo.Text, e);
        }

        private void FrmCheckBookDetails_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cheque Book Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cheque Book Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckBookDetails");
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

        private void TxtCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label4, LblHelp1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckBookDetails");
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

        private void TxtCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckBookDetails");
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

        private void TxtCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStartingNo_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxtStartingNo.Text != "" && TxtEndNo.Text != "")
                //{
                //    if (StrAction == "Save")
                //    {
                //        int a = 0;
                //        DataTable dt = new DataTable();
                //        dt = BL.SelectCheckBookDetails1(TxtCode.Text, TxtStartingNo.Text, TxtEndNo.Text, "StdEnd");
                //        if (dt.Rows.Count > 0)
                //        {
                //            a = Convert.ToInt16(dt.Rows[0].ToString());
                //        }
                //        if (a > 0)
                //        {
                //            MessageBox.Show("Cheque No Already Exist", CompanyName);
                //            TxtStartingNo.Clear();
                //            TxtEndNo.Clear();
                //        }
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

        private void TxtEndNo_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxtStartingNo.Text != "" && TxtEndNo.Text != "")
                //{
                //    if (StrAction == "Save")
                //    {
                //        int a = 0;
                //        con = SW.SwotConnection();
                //        DataTable dt = new DataTable();
                //        dt = BL.SelectCheckBookDetails1(TxtCode.Text,TxtStartingNo.Text,TxtEndNo.Text,"StdEnd");
                //        if (dt.Rows.Count>0)
                //        {
                //            a = Convert.ToInt16(dt.Rows[0][0].ToString());
                //        }
                //        if (a > 0)
                //        {
                //            MessageBox.Show("Cheque No Already Exist", CompanyName);
                //            TxtStartingNo.Clear();
                //            TxtEndNo.Clear();
                //        }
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

        private void BtnLoad_Click(object sender, EventArgs e)
        {
            Column checkboxCol = GrdflxCheck.Cols[2];
            checkboxCol.DataType = typeof(Boolean);
            checkboxCol.Width = 90;
            if (TxtCode.Text != "")
            {
                if (TxtStartingNo.Text != "" && TxtEndNo.Text != "")
                {
                    int StartNo = Convert.ToInt32(TxtStartingNo.Text);
                    int EndNo = Convert.ToInt32(TxtEndNo.Text);
                    if (EndNo > StartNo)
                    {
                        List<Int32> allDates = new List<Int32>();
                        for (int i = StartNo; i <= EndNo; i++)
                        {
                            allDates.Add(i);
                        }
                        GrdflxCheck.Rows.Count = 1;
                        if (allDates.Count > 0)
                        {
                            for (int k = 0; k < allDates.Count; k++)
                            {
                                GrdflxCheck.Rows.Add();
                                GrdflxCheck[k + 1, 1] = allDates[k].ToString();
                            }
                            SW.SWRowHeaderNocomp(GrdflxCheck);
                        }

                    }

                    else
                    {
                        MessageBox.Show("Ending Date Should Be Greater then Starting Date", SW.strCompanyName);
                        return;

                    }
                }
            }
            else
            {
                MessageBox.Show("Please select the Bank", SW.strCompanyName);
                return;
            }
        }

        private bool checkcheque()
        {
            bool Check = true;
            int RowCount = GrdflxCheck.Rows.Count;
            int j = 0;
            while (j < RowCount - 1)
            {
                if (Convert.ToBoolean(GrdflxCheck[j + 1,2]) == true)
                {

                    if (Convert.ToString(GrdflxCheck[j + 1, 3]) == "")
                    {
                        string Cheque =Convert.ToString(GrdflxCheck[j + 1,1]);
                        Check = false;
                        MessageBox.Show("Please specify the Reason for cancelled Cheque  " + Cheque + " ", SW.strCompanyName);
                        return Check;

                    }
                   
                    j = j + 1;
                }
                else
                {
                    j = j + 1;
                }
            }
            return Check;
        }

        private void TxtSSerielNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CheckBookDetails");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckBookDetails");
            FrmV.ShowDialog(this);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TpOverTimeForm, e);
            base.OnKeyDown(e);

        }

        private void TxtDte_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDte);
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
                MessageBox.Show(ex.Message.ToString());
            }





        }
        
    }
}
