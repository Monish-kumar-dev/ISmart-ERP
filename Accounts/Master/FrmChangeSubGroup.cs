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
    public partial class FrmChangeSubGroup : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        
        DataTable dt = new DataTable();
        //string FlagCrDr = "";
        SqlConnection con;
     //   SqlCommand cmd;
       // SqlDataReader TheReader;

        public FrmChangeSubGroup()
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

        private void FrmDepartment_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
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

        private void FrmDepartment_FormClosing(object sender, FormClosingEventArgs e)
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
                case "SubGroupMaster":
                    SW.SWComSearch("select distinct AccountCode,AccountName from tbl_ChangeSubGroup", "SubGroupMaster", "AccountCode", "AccountName", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Account":
                    SW.SWComSearch("select AccCode,AccName,AccHead from Tbl_Account where AccYear='" + MdlAuto.StrAccYear + "'", "Account", "AccCode", "AccName", this, "where", "Account Code", "Account Name", "Asc", "AccHead", "Sub Group Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                  case "NewGroup":
                    SW.SWComSearch("select AccHead,SchCategory,MainGroupName from viwaccsubgroupnew", "NewGroup", "AccHead", "SchCategory", this, "", "Account Head", "Schedule Category", "Asc", "MainGroupName", "Main Group", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SubGroupMaster":
                    TxtSSubGroupName.Text = FrmView.listvar;
                    break;
                case "Account":
                    TxtAccountCode.Text = FrmView.listvar;
                    TxtAccountName.Text = FrmView.ListSubVar;
                    TxtSubGroupNameExist.Text = FrmView.ListSubVar1;

                    con = SW.SwotConnection();
                    DataTable dta = new DataTable();
                    dta = BL.SelectChangeSubGroupMaster(TxtAccountCode.Text, "ShwRecAcc", "");                  
                    if (dta.Rows.Count>0)
                    {
                       for(int i=0;i<dta.Rows.Count;i++)
                        {
                            txtSchCategoryExist.Text = dta.Rows[i]["SchCategory"].ToString();
                            txtMainGroupExist.Text = dta.Rows[i]["Maingroup"].ToString();
                        }
                    }
                    break;
                case "NewGroup":
                    TxtSubGroupNameNew.Text = FrmView.listvar;
                    txtSchCategoryNew.Text = FrmView.ListSubVar;
                    txtMainGroupNew.Text = FrmView.ListSubVar1;
                    break;
              
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertSubGroupMaster(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertSubGroupMaster(StrFlagtype);
            }
        }

        private void InsertSubGroupMaster(String Type)
        {
            String strFallsUnder = "";
            dt.Rows.Clear();
            dt = BL.ChangeSubGroupMaster(TxtAccountCode.Text,TxtAccountName.Text,TxtSubGroupNameExist.Text,TxtSubGroupNameNew.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,txtSchCategoryExist.Text,txtSchCategoryNew.Text,txtMainGroupExist.Text,txtMainGroupNew.Text);

            //string FlagCrDr;
            //FlagCrDr = "";
            con = SW.SwotConnection();
            DataTable dti = new DataTable();
            dti = BL.SelectChangeSubGroupMaster("", "INSGP",TxtSubGroupNameNew.Text);
            if (dti.Rows.Count>0)
            {
                for(int i=0;i<dti.Rows.Count;i++)
                {
                    strFallsUnder = dti.Rows[i]["FallsUnder"].ToString();

                    switch (strFallsUnder)
                    {
                        case "Direct Expenses":
                          //  FlagCrDr = "D";
                            break;
                        case "Indirect Expenses":
                          //  FlagCrDr = "D";
                            break;
                        case "Fixed Assets":
                           // FlagCrDr = "D";
                            break;
                        case "Current Assets":
                          //  FlagCrDr = "D";
                            break;
                        case "Direct Incomes":
                          //  FlagCrDr = "C";
                            break;
                        case "Indirect Incomes":
                          //  FlagCrDr = "C";
                            break;
                        case "Trading Income":
                           // FlagCrDr = "C";
                            break;
                        case "Trading Expenses":
                         //   FlagCrDr = "D";
                            break;

                        case "Current Liabilities":
                         //   FlagCrDr = "C";
                            break;

                        case "Fixed Liabilities":
                         //   FlagCrDr = "C";
                            break;
                        case "Investments":
                         //   FlagCrDr = "C";
                            break;
                    }
                    
                 
                }
            }

            con = SW.SwotConnection();
            con.Open();
            DataTable dts = new DataTable();
                        dts = BL.ChangeSubGroupMaster1(TxtAccountCode.Text,TxtSubGroupNameNew.Text,txtSchCategoryNew.Text,txtMainGroupNew.Text,
                            strFallsUnder,MdlAuto.StrAccYear);

            //String Sql = "Update Tbl_Account set AccHead='" + TxtSubGroupNameNew.Text + "',SchCategory='" + txtSchCategoryNew.Text + "',MainGroup='" + txtMainGroupNew.Text + "',FallsUnder='"+ strFallsUnder+"',FlagCrDr='" + FlagCrDr + "' where AccCode='" + TxtAccountCode.Text + "' and AccYear='" + MdlAuto.StrAccYear + "' ";
           con.Close();
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtAccountCode.Focus();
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
                }
                if (TxtAccountCode.Text == "")
                {
                    MessageBox.Show("Account Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtAccountCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    TxtAccountCode.Focus();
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

        private void TxtSDepartmentCode_Leave(object sender, EventArgs e)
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

   

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSSubGroupName.Clear();
                FillGrid();               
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
            GrdSubGroup.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            DataTable dtf = new DataTable();
            dtf = BL.SelectChangeSubGroupMaster("","FillGrid","");
            if (dtf.Rows.Count>0)
            {
              for(int i=0;i<dtf.Rows.Count;i++)
                {
                    GrdSubGroup.Rows.Add();
                    GrdSubGroup.Rows[i].Cells[0].Value = dtf.Rows[i]["AccountCode"].ToString();
                    GrdSubGroup.Rows[i].Cells[1].Value = dtf.Rows[i]["AccountName"].ToString();
                    GrdSubGroup.Rows[i].Cells[2].Value = dtf.Rows[i]["SubGroupNameExist"].ToString();
                    GrdSubGroup.Rows[i].Cells[3].Value = dtf.Rows[i]["SchCategoryExist"].ToString();
                }
            }
        }



        private void TxtSSubGroupName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSSubGroupName.Text != "")
                {
                    DataTable dtt = new DataTable();
                    dtt = BL.SelectChangeSubGroupMaster(TxtSSubGroupName.Text, "TextChanged", "");
                    GrdSubGroup.Rows.Clear();
                    if (dtt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dtt.Rows.Count; i++)
                        {
                            GrdSubGroup.Rows.Add();
                            GrdSubGroup.Rows[i].Cells[0].Value = dtt.Rows[i]["AccountCode"].ToString();
                            GrdSubGroup.Rows[i].Cells[1].Value = dtt.Rows[i]["AccountName"].ToString();
                            GrdSubGroup.Rows[i].Cells[2].Value = dtt.Rows[i]["SubGroupNameExist"].ToString();
                            GrdSubGroup.Rows[i].Cells[3].Value = dtt.Rows[i]["SchCategoryExist"].ToString();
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

        private void TxtSSubGroupName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SubGroupMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChangeSubGroup");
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

        private void TxtSSubGroupName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSSubGroupName, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSubGroupName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SubGroupMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChangeSubGroup");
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

        private void TxtSSubGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubGroupMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChangeSubGroup");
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

        private void GrdSubGroup_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSubGroup.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSubGroup.CurrentCell.ColumnIndex == 4)
                    {
                        FrmChangeSubGroup_Activated("", e);
                        StrAction = "Update";
                        TxtAccountCode.Text = Convert.ToString(GrdSubGroup.CurrentRow.Cells[0].Value);
                        TxtAccountName.Text = Convert.ToString(GrdSubGroup.CurrentRow.Cells[1].Value);
                        TxtSubGroupNameExist.Focus();
                        DisplayHeaderTable(TxtAccountCode.Text, "Select");
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSubGroup.CurrentCell.ColumnIndex == 5)
                    {
                        FrmChangeSubGroup_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectChangeSubGroupMaster(Convert.ToString(GrdSubGroup.CurrentRow.Cells[0].Value), "Delete","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);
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
            string SAccountCode = Convert.ToString(GrdSubGroup.CurrentRow.Cells[0].Value);
            SelectDtData = BL.SelectChangeSubGroupMaster(SAccountCode, "Select","");
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    TxtAccountCode.Text = SelectDtData.Rows[i]["AccountCode"].ToString();
                    TxtAccountName.Text = SelectDtData.Rows[i]["AccountName"].ToString();
                    TxtSubGroupNameExist.Text = SelectDtData.Rows[i]["SubGroupNameExist"].ToString();
                    TxtSubGroupNameNew.Text = SelectDtData.Rows[i]["SubGroupNameNew"].ToString(); 
                    txtSchCategoryExist.Text = SelectDtData.Rows[i]["SchCategoryExist"].ToString();
                    txtSchCategoryNew.Text = SelectDtData.Rows[i]["SchCategoryNew"].ToString();
                    txtMainGroupExist.Text = SelectDtData.Rows[i]["MainGroupExist"].ToString();
                    txtMainGroupNew.Text = SelectDtData.Rows[i]["MainGroupNew"].ToString();
                }
            }
        }

        private void GrdSubGroup_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSubGroup);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSubGroup_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSubGroup);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmChangeSubGroup_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSubGroup);
                SW.SWRowHeaderNo(GrdSubGroup);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtAccountCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChangeSubGroup");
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

        private void TxtAccountCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChangeSubGroup");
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

        private void TxtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Account");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChangeSubGroup");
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

        private void TxtAccountCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblF1Help.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblF1Help.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGroupNameNew_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("NewGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChangeSubGroup");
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

        private void TxtSubGroupNameNew_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("NewGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChangeSubGroup");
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

        private void TxtSubGroupNameNew_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("NewGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ChangeSubGroup");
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

        private void TxtSubGroupNameNew_Enter(object sender, EventArgs e)
        {
            try
            {
                LblF1Help.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGroupNameNew_Leave(object sender, EventArgs e)
        {
            try
            {
                LblF1Help.Visible = false;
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

        private void FrmChangeSubGroup_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Change Sub Group", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Change Sub Group", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtSubGroupNameNew_TextChanged(object sender, EventArgs e)
        {

        }
    }
}
