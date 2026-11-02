using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;

namespace SWOT_MFG
{
    public partial class GroupHeader : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        String FlagCrDr;
        String a;
        DataTable dt = new DataTable();
        bool ChkFlag = true;
        int IncNo;     
        SqlConnection con;
          public GroupHeader()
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
                  
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";

                    DataTable Dt = new DataTable();
                    Dt = BL.SelectMainGroupHeader(txtMainGroup.Text, "Codegen", txtUnderGroupName.Text);
                    if (Dt.Rows.Count > 0)
                    {
                        TxtEntryNo.Text = Convert.ToString(Dt.Rows[0]["EntryNo"]);
                    }
                }
                else
                {
                    StrAction = "Update";
                }
                if (txtGroupHeaderName.Text == "")
                {
                    MessageBox.Show("Group Header should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtGroupHeaderName.Focus();
                }
                else
                {
                    CrDb();
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
                listCategory.Items.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertIntoTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertIntoTable(StrFlagtype);
            }
            else if (StrAction == "Delete")
            {
                StrFlagtype = "Delete";
                InsertIntoTable(StrFlagtype);
            }
        }
        private void InsertIntoTable(String Type)
        {

            if (StrAction == "Save")
            {
                CodeGen();
            }
            dt.Rows.Clear();

            dt = BL.MainGroupHeader(txtGroupHeaderName.Text, txtGroupHeaderName.Text, "0", "0", "", txtFallsUnder.Text, FlagCrDr, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), txtMainGroup.Text, txtScheduleDescription.Text, txtUnderSchedule.Text, Type,txtUnderGroupName.Text,IncNo,TxtEntryNo.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "Group Header");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                txtGroupHeaderName.Focus();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectMainGroupHeader("", "GroupAutoComplete", "");
                SW.SWSetAutoCompleteTextBox(txtGroupHeaderName, DtSelect);
                CodeGen();
                //*****//
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }


        private void CrDb()
        {
            switch (txtFallsUnder.Text)
            {
                case "Direct Expenses":
                    FlagCrDr = "D";
                    break;
                case "Indirect Expenses":
                    FlagCrDr = "D";
                    break;
                case "Direct Incomes":
                    FlagCrDr = "C";
                    break;
                case "Indirect Incomes":
                    FlagCrDr = "C";
                    break;
                case "Trading Income":
                    FlagCrDr = "C";
                    break;
                case "Trading Expenses":
                    FlagCrDr = "D";
                    break;
                case "Current Assets":
                    FlagCrDr = "D";
                    break;
                case "Current Liabilities":
                    FlagCrDr = "C";
                    break;
                case "Fixed Assets":
                    FlagCrDr = "D";
                    break;
                case "Fixed Liabilities":
                    FlagCrDr = "C";
                    break;
            }
        }

        private void GroupHeader_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdAccCategory);
                SW.SWRowHeaderNo(GrdAccCategory);
                StrAction = "Save";
                FillGrid();
                SW.SetFunctionalrights("Accounts", "Group Header");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectMainGroupHeader("", "GroupAutoComplete", "");
                SW.SWSetAutoCompleteTextBox(txtGroupHeaderName, DtSelect);
                //*****//
                SW.SWFormButtonStatus(this, "Save");
                txtGroupHeaderName.Focus();
                CodeGen();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    //IncNo = SW.SWGetMaxCode("Tbl_GenMatReqHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                    IncNo = SW.SWGetMaxCode("Tbl_MainGroupHeader", "Incno", "UnderGroupHeaderName", "MaingroupName", txtMainGroup.Text,txtUnderGroupName.Text );
                    //sql = "SELECT MAX(" + strFieldName + ") as IncNo FROM " + strTableName + " where " + strCondField + " ='" + strCondName1 + "' and " + strCondName + " ='" + strCondField1 + "'";
                   // TxtEntryNo.Text = Convert.ToString(IncNo);

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GroupHeaderAutoComplete()
        {
            //AutoCompleteStringCollection namesCollection = new AutoCompleteStringCollection();
            DataTable DtSelect = new DataTable();
            DtSelect = BL.SelectMainGroupHeader("", "GroupAutoComplete", "");
            SW.SWSetAutoCompleteTextBox(txtGroupHeaderName, DtSelect);
            //if (DtSelect.Rows.Count > 0)
            //{
            //    for (int i = 0; i < DtSelect.Rows.Count; i++)
            //    {
            //        namesCollection.Add(DtSelect.Rows[i]["GName"].ToString());
            //    }
            //}
            //txtGroupHeaderName.AutoCompleteMode = AutoCompleteMode.Suggest;
            //txtGroupHeaderName.AutoCompleteSource = AutoCompleteSource.CustomSource;
            //txtGroupHeaderName.AutoCompleteCustomSource = namesCollection;

        }
        private void GroupHeader_KeyPress(object sender, KeyPressEventArgs e)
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
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Accounts", "Group Header");
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    GrdAccCategory.Rows.Clear();
                    listCategory.Items.Clear();
                    CodeGen();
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

        private void GroupHeader_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("Accounts", "Group Header");
                e.Cancel = true;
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


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Group":
                    SW.SWComSearch("select distinct Code,MainGroupName from Tbl_MainGroupHeader", "Group", "Code", "MainGroupName", this, "", "Group Head Code", "Main Group", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "UnderGroupHeader":
                    SW.SWComSearch("select distinct Code,MainGroupName,UnderSchedule,SchCategory from Tbl_MainGroupHeader", "UnderGroupHeader", "Code", "MainGroupName", this, "", "Group Head Code", "Main Group", "Asc", "UnderSchedule", "Under Schedule", "SchCategory", "Schdule Description", "", "", "", "", "", "", "", 0, "");
                    break;
                    
            }
        }


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Group":
                    txtsGroupHeader.Text = FrmView.listvar;
                    break;
                case"UnderGroupHeader":
                    txtUnderGroupName.Text = FrmView.listvar;
                    txtMainGroup.Text = FrmView.ListSubVar;
                    txtUnderSchedule.Text = FrmView.ListSubVar1;
                    txtFallsUnder.Text = FrmView.ListSubVar2;
                    break;
            }
        }

        private void GrdAccCategory_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdAccCategory.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdAccCategory.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Accounts", "Group Header");
                        //GroupHeader_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string Receipt = Convert.ToString(GrdAccCategory.CurrentRow.Cells[0].Value);
                        txtGroupHeaderName.Text = Convert.ToString(GrdAccCategory.CurrentRow.Cells[0].Value);
                        txtMainGroup.Text = Convert.ToString(GrdAccCategory.CurrentRow.Cells[1].Value);

                        DisplayHeaderTable(Receipt, "Select");

                        TbCtrlAccountCategory.SelectedTab = GrpSchedule;
                        // TxtCustName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdAccCategory.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Accounts", "Group Header");
                        //GroupHeader_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectMainGroupHeader(Convert.ToString(GrdAccCategory.CurrentRow.Cells[0].Value), "Delete","");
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
                                DtSelect = BL.SelectMainGroupHeader("", "GroupAutoComplete", "");
                                SW.SWSetAutoCompleteTextBox(txtGroupHeaderName, DtSelect);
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

        public void DisplayHeaderTable(String FallUnder, String Type)
        {

            DataTable SelectDtData = new DataTable();
            string SVoucherNo = Convert.ToString(GrdAccCategory.CurrentRow.Cells[0].Value);
            SelectDtData = BL.SelectMainGroupHeader(SVoucherNo, Type,"");
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    txtGroupHeaderName.Text = SelectDtData.Rows[i]["Code"].ToString();
                    txtFallsUnder.Text = SelectDtData.Rows[i]["SchCategory"].ToString();
                    txtUnderGroupName.Text = SelectDtData.Rows[i]["UnderGroupHeaderName"].ToString();
                    txtMainGroup.Text = SelectDtData.Rows[i]["MainGroupName"].ToString();
                    txtUnderSchedule.Text = SelectDtData.Rows[i]["UnderSchedule"].ToString();
                    txtScheduleDescription.Text = SelectDtData.Rows[i]["SchDescription"].ToString();
                    TxtEntryNo.Text = Convert.ToString(SelectDtData.Rows[i]["Entryno"]);
                }
            }
        }

        private void GrdAccCategory_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAccCategory);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAccCategory_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAccCategory);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            GrdAccCategory.Rows.Clear();
            con = SW.SwotConnection();
            DataTable dt = new DataTable();
            dt = BL.SelectMainGroupHeader("","FillGrid","");
            if (dt.Rows.Count>0)
            {
               for(int i=0;i<dt.Rows.Count;i++)
                {
                    GrdAccCategory.Rows.Add();
                    GrdAccCategory.Rows[i].Cells[0].Value = dt.Rows[i]["Code"].ToString();
                    GrdAccCategory.Rows[i].Cells[1].Value = dt.Rows[i]["MainGroupName"].ToString();
                }
            }
        }

        private void listCategory_DoubleClick(object sender, EventArgs e)
        {
            if (txtUnderGroupName.Text == "")
            {
                if (a == "1")
                {
                    txtFallsUnder.Text = listCategory.Text;
                    txtFallsUnder.Focus();
                }
                else if (a == "2")
                {
                    txtMainGroup.Text = listCategory.Text;
                    txtMainGroup.Focus();
                }

                else

                    //if (listCategory.Items.Count == 25)
                    //{

                    txtUnderSchedule.Text = listCategory.Text;
                if (txtUnderSchedule.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    DataTable dt = new DataTable();
                    dt = BL.SelectMainGroupHeader("", "List2", txtUnderSchedule.Text);
                    if (dt.Rows.Count > 0)
                    {
                        txtUnderSchedule.Text = dt.Rows[0]["UnderSchedule"].ToString();
                        txtScheduleDescription.Text = dt.Rows[0]["ScheduleDescription"].ToString();
                        txtFallsUnder.Text = dt.Rows[0]["ScheduleDescription"].ToString();
                    }
                }
            }
               // txtUnderSchedule.Focus();
           //}    
        }

        private void txtUnderSchedule_Enter(object sender, EventArgs e)
        {
            listCategory.Items.Clear();
          
            //listCategory.Items.Add("Schedule I");
            //listCategory.Items.Add("Schedule II");
            //listCategory.Items.Add("Schedule III");
            //listCategory.Items.Add("Schedule IV");
            //listCategory.Items.Add("Schedule V");
            //listCategory.Items.Add("Schedule VI");
            //listCategory.Items.Add("Schedule VII");
            //listCategory.Items.Add("Schedule VIII");
            //listCategory.Items.Add("Schedule IX");
            //listCategory.Items.Add("Schedule X");
            //listCategory.Items.Add("Schedule XI");
            //listCategory.Items.Add("Schedule XII");
            //listCategory.Items.Add("Schedule XIII");
            //listCategory.Items.Add("Schedule XIV");
            //listCategory.Items.Add("Schedule XV");
            //listCategory.Items.Add("Schedule XVI");
            //listCategory.Items.Add("Schedule XVII");
            //listCategory.Items.Add("Schedule XVIII");
            //listCategory.Items.Add("Schedule IXX");
            //listCategory.Items.Add("Schedule XX");
            //listCategory.Items.Add("Schedule XXI");
            //listCategory.Items.Add("Schedule XXII");
            //listCategory.Items.Add("Schedule XXIII");
            //listCategory.Items.Add("Schedule XXIV");
            //listCategory.Items.Add("Schedule XXV");


            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            dt = BL.SelectMainGroupHeader("", "List1","");
             
            if (dt.Rows.Count > 0)
            {
                for (int j = 0; j < dt.Rows.Count; j++)
                {
                    listCategory.Items.Add(dt.Rows[j]["SchCode"].ToString());
                }
            }

            txtUnderSchedule.Focus();
            a = "3";
        }

        private void txtUnderSchedule_Validated(object sender, EventArgs e)
        {
            String Flag;
            if (txtUnderSchedule.Text != "")
            {
                Flag = "";
                switch (txtUnderSchedule.Text)
                {
                    case "Schedule I":
                        Flag = "Y";
                        break;
                    case "Schedule II":
                        Flag = "Y";
                        break;
                    case "Schedule III":
                        Flag = "Y";
                        break;
                    case "Schedule IV":
                        Flag = "Y";
                        break;
                    case "Schedule V":
                        Flag = "Y";
                        break;
                    case "Schedule VI":
                        Flag = "Y";
                        break;
                    case "Schedule VII":
                        Flag = "Y";
                        break;
                    case "Schedule VIII":
                        Flag = "Y";
                        break;
                    case "Schedule IX":
                        Flag = "Y";
                        break;
                    case "Schedule X":
                        Flag = "Y";
                        break;
                    case "Schedule XI":
                        Flag = "Y";
                        break;
                    case "Schedule XII":
                        Flag = "Y";
                        break;
                    case "Schedule XIII":
                        Flag = "Y";
                        break;
                    case "Schedule XIV":
                        Flag = "Y";
                        break;
                    case "Schedule XV":
                        Flag = "Y";
                        break;
                    case "Schedule XVI":
                        Flag = "Y";
                        break;
                    case "Schedule XVII":
                        Flag = "Y";
                        break;
                    case "Schedule XVIII":
                        Flag = "Y";
                        break;
                    case "Schedule IXX":
                        Flag = "Y";
                        break;
                    case "Schedule XX":
                        Flag = "Y";
                        break;
                    case "Schedule XXI":
                        Flag = "Y";
                        break;
                    case "Schedule XXII":
                        Flag = "Y";
                        break;
                    case "Schedule XXIII":
                        Flag = "Y";
                        break;
                    case "Schedule XXIV":
                        Flag = "Y";
                        break;
                    case "Schedule XXV":
                        Flag = "Y";
                        break;
                }
                //if (Flag != "Y")
                //{
                //    MessageBox.Show("Select Correct Schedule", SW.strCompanyName);
                //    txtUnderSchedule.Focus();
                //}
            }
        }

        private void txtFallsUnder_Enter(object sender, EventArgs e)
        {

            listCategory.Items.Clear();

            //con = SW.SwotConnection();
            //con.Open();
            //string StrSql = "select distinct MainGroupName from Tbl_MainGroupHeader";
            //cmd = new SqlCommand(StrSql, con);
            //TheReader = cmd.ExecuteReader();
            //if (TheReader.HasRows)
            //{
            //    while (TheReader.Read())
            //    {
            //        txtMainGroup.Text = TheReader["MainGroupName"].ToString();
            //    }
            //}
            //else
            //{
            //    listCategory.Items.Clear();
            //}
            //a = "1";
        }

        private void txtMainGroup_Enter(object sender, EventArgs e)
        {
            listCategory.Items.Clear();
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            dt = BL.SelectMainGroupHeader("","TxtMain","");
            
            if (dt.Rows.Count > 0)
            {

                for (int j = 0; j < dt.Rows.Count; j++)
                {
                    listCategory.Items.Add(dt.Rows[j]["MainCategory"].ToString());
                }

               
                
            }            
            a = "2";
        }

        private void TbCtrlAccountCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlAccountCategory.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Accounts", "Group Header");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                      
                    }
                }
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtGroupHeaderName_Enter(object sender, EventArgs e)
        {
            listCategory.Items.Clear();
        }

        private void txtScheduleDescription_Enter(object sender, EventArgs e)
        {
            listCategory.Items.Clear();
        }

        private void txtGroupHeaderName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtGroupHeaderName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_MainGroupHeader", "Code", txtGroupHeaderName.Text) == false)
                        {
                            txtGroupHeaderName.Text = "";
                            txtGroupHeaderName.Focus();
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

        private void txtsGroupHeader_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Group");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GroupHeader");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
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

        private void txtsGroupHeader_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Group");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GroupHeader");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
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

        private void txtsGroupHeader_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(txtsGroupHeader, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsGroupHeader_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Group");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GroupHeader");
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

        private void txtsGroupHeader_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsGroupHeader_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (txtsGroupHeader.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    dt = BL.SelectMainGroupHeader(txtsGroupHeader.Text, "TextChanged","");
                    GrdAccCategory.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdAccCategory.Rows.Add();
                            GrdAccCategory.Rows[i].Cells[0].Value = dt.Rows[i]["Code"].ToString();
                            GrdAccCategory.Rows[i].Cells[1].Value = dt.Rows[i]["MainGroupName"].ToString();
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

        private void GroupHeader_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Header", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Header", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
            txtsGroupHeader.Clear();
            txtsGroupHeader.Focus();
        }

        private void txtMainGroup_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtUnderSchedule_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtScheduleDescription_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtGroupHeaderName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void txtGroupHeaderName_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtUnderGroupName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("UnderGroupHeader");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GroupHeader");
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

        private void txtUnderGroupName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("UnderGroupHeader");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GroupHeader");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                if (e.KeyCode == Keys.Delete || e.KeyCode == Keys.Back)
                {
                    ((TextBox)sender).Clear();
                }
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

        private void txtUnderGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != 8)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("UnderGroupHeader");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GroupHeader");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                   
                    e.Handled = true;
                }
                else if (e.KeyChar == 8)
                {
                    ((TextBox)sender).Clear();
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

        private void txtUnderGroupName_TextChanged(object sender, EventArgs e)
        {

        }

        private void listCategory_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TbCtrlAccountCategory, e);
            base.OnKeyDown(e);

        }

    }
}
