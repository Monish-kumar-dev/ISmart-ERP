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
    public partial class FrmLeaveSetting : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();
        public FrmLeaveSetting()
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

        private void FrmLeaveSetting_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLeaveSetting);
                SW.SWRowHeaderNo(GrdLeaveSetting);
                SW.SetFunctionalrights("HR", "Leave Settings");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbMinServiceType.Text = "Months";
                FillGrid();
                CmbLeaveType.Focus();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmLeaveSetting_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmLeaveSetting_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Leave Settings");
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

        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                if (SW.ChkRepeatData("tbl_leavesetting", "ShortName", txtShortName.Text) == false)
                {
                    txtShortName.Text = "";
                    txtShortName.Focus();
                    return;
                }
            }
            DataTable dt = new DataTable();
            string BeforeAfter = "";
            if (Rbbeforeandafter.Checked == true)
            {
                BeforeAfter = "AND";
            }
            else if (Rbbeforeorafter.Checked == true)
            {
                BeforeAfter = "OR";
            }
            int ChkLeave = 0;
            if (chkLeave.Checked == true)
            {
                ChkLeave = 1;
            }
            else
            {
                ChkLeave = 0;
            }

            dt = BL.LeaveSetting(CmbLeaveType.Text, Convert.ToInt16(numMaxLeaves.Text), CmbMaxLeaveType.Text, 
                Convert.ToInt16(numPaidLeaves.Text), CmbPaidLeaveType.Text, Convert.ToInt16(numMinSevice.Text), 
                CmbMinServiceType.Text, TxtDescription.Text,MdlAuto.StrUserName,Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"),
                Type, CboLeaveCarry.Text, txtShortName.Text, BeforeAfter, CmbLeaveTaken.Text, ChkLeave);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information); 
                Clear();
                CmbMinServiceType.Text = "Months";
                FillGrid();
                SW.SetFunctionalrights("HR", "Leave Settings");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbLeaveType.Enabled = true;
                CmbLeaveTaken.SelectedIndex = -1;
                Rbbeforeandafter.Checked = false;
                Rbbeforeorafter.Checked = false;
                CmbLeaveType.Focus();
                chkLeave.Checked = false;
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
                if (CmbLeaveType.Text == "")
                {
                    MessageBox.Show("Leave Type not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmbLeaveType.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdLeaveSetting))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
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
                    SW.SetFunctionalrights("HR", "Leave Settings");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    Clear();
                    FillGrid();
                    Rbbeforeandafter.Checked = false;
                    Rbbeforeorafter.Checked = false;
                    StrAction = "Save";
                    CmbLeaveTaken.SelectedIndex = -1;
                    CmbLeaveType.Enabled = true;
                    CmbLeaveType.Focus();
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

        private void Clear()
        {
            CmbLeaveType.SelectedIndex = -1;
            CmbSLeaveType.SelectedIndex = -1;
            CmbMaxLeaveType.SelectedIndex = -1;
            CmbPaidLeaveType.SelectedIndex = -1;
            CmbMinServiceType.SelectedIndex = -1;
            CboLeaveCarry.SelectedIndex = -1;
            TxtDescription.Clear();
            numMaxLeaves.Text = "0";
            numPaidLeaves.Text = "0";
            numMinSevice.Text = "0";
            txtShortName.Clear();
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                Clear();
                CmbLeaveType.Enabled = true;
                CmbLeaveType.Focus();
                SW.SWFormButtonStatus(this, "Save");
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

        private void FillGrid()
        {
           // GrdLeaveSetting.Rows.Clear();
            DataTable Dt1 = new DataTable();
            Dt1 = BL.DeleteLeaveSetting("", "EditFill");
            if (Dt1.Rows.Count > 0)
            {
                for (int i = 0; i < Dt1.Rows.Count; i++)
                {

                    GrdLeaveSetting.AutoGenerateColumns = false;
                    GrdLeaveSetting.DataSource = Dt1;
                    SW.SWRowHeaderNo(GrdLeaveSetting);

                    //GrdLeaveSetting.Rows.Add();
                    //GrdLeaveSetting.Rows[i].Cells[0].Value = Dt1.Rows[i]["LeaveType"].ToString();
                    //GrdLeaveSetting.Rows[i].Cells[1].Value = Dt1.Rows[i]["MaximumLeaves"].ToString();
                    //GrdLeaveSetting.Rows[i].Cells[2].Value = Dt1.Rows[i]["PaidLeaves"].ToString();
                    //GrdLeaveSetting.Rows[i].Cells[3].Value = Dt1.Rows[i]["MinimumService"].ToString();
                }
            }
        }


        private void FillGrid1()
        {
            DataTable Dt1 = new DataTable();
            Dt1 = BL.DeleteLeaveSetting("", "Showall");
            if (Dt1.Rows.Count > 0)
            {
                for (int i = 0; i < Dt1.Rows.Count; i++)
                {

                    GrdLeaveSetting.AutoGenerateColumns = false;
                    GrdLeaveSetting.DataSource = Dt1;
                    SW.SWRowHeaderNo(GrdLeaveSetting);
 
                }
            }
        }

        private void CmbLeaveType_Validated(object sender, EventArgs e)
        {
            try
            {
                if (CmbLeaveType.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_LeaveSetting", "LeaveType", CmbLeaveType.Text) == false)
                        {
                            CmbLeaveType.SelectedIndex = -1;
                            CmbLeaveType.Focus();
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

        private void CmbSLeaveType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbSLeaveType.Text != "")
                {
                    //GrdLeaveSetting.Rows.Clear();
                    DataTable Dt1 = new DataTable();
                    Dt1 = BL.DeleteLeaveSetting(CmbSLeaveType.Text, "Select");
                    if (Dt1.Rows.Count > 0)
                    {
                        GrdLeaveSetting.AutoGenerateColumns = false;
                        GrdLeaveSetting.DataSource = Dt1;
                        SW.SWRowHeaderNo(GrdLeaveSetting);

                        //for (int i = 0; i < Dt1.Rows.Count; i++)
                        //{
                        //    GrdLeaveSetting.Rows.Add();
                        //    GrdLeaveSetting.Rows[i].Cells[0].Value = Dt1.Rows[i]["LeaveType"].ToString();
                        //    GrdLeaveSetting.Rows[i].Cells[1].Value = Dt1.Rows[i]["MaximumLeaves"].ToString() + '-' + Dt1.Rows[i]["MaximumLeaves"].ToString();
                        //    GrdLeaveSetting.Rows[i].Cells[2].Value = Dt1.Rows[i]["PaidLeaves"].ToString() + '-' + Dt1.Rows[i]["MaximumLeaves"].ToString();
                        //    GrdLeaveSetting.Rows[i].Cells[3].Value = Dt1.Rows[i]["MinimumService"].ToString() + '-' + Dt1.Rows[i]["MaximumLeaves"].ToString();
                        //}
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

        private void GrdLeaveSetting_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdLeaveSetting.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdLeaveSetting.CurrentCell.ColumnIndex == 4)
                    {
                        //FrmLeaveSetting_Activated("", e);
                        SW.SetFunctionalrights("HR", "Leave Settings");
                        StrAction = "Update";
                        CmbLeaveType.Enabled = false;
                        CmbLeaveType.Text = Convert.ToString(GrdLeaveSetting.CurrentRow.Cells[0].Value);
                        DataTable Dt1 = new DataTable();
                        Dt1 = BL.DeleteLeaveSetting(CmbLeaveType.Text, "select");
                        if (Dt1.Rows.Count > 0)
                        {
                            for (int i = 0; i < Dt1.Rows.Count; i++)
                            {
                                numMaxLeaves.Text = Dt1.Rows[i]["MaximumLeaves"].ToString();
                                CmbMaxLeaveType.Text = Dt1.Rows[i]["MaximumLeaveType"].ToString();
                                numPaidLeaves.Text = Dt1.Rows[i]["PaidLeaves"].ToString();
                                CmbPaidLeaveType.Text = Dt1.Rows[i]["PaidLeaveType"].ToString();
                                numMinSevice.Text = Dt1.Rows[i]["MinimumService"].ToString();
                                CmbMinServiceType.Text = Dt1.Rows[i]["MinimumServiceType"].ToString();
                                TxtDescription.Text = Dt1.Rows[i]["Remarks"].ToString();
                                CboLeaveCarry.Text = Dt1.Rows[i]["LeaveCarryForward"].ToString();
                                txtShortName.Text = Dt1.Rows[i]["ShortName"].ToString();
                                if (Dt1.Rows[i]["BeforeAfter"].ToString() == "OR")
                                {
                                    Rbbeforeorafter.Checked = true;
                                }
                                else if (Dt1.Rows[i]["BeforeAfter"].ToString() == "AND")
                                {
                                    Rbbeforeandafter.Checked = true;
                                }
                                CmbLeaveTaken.Text = Dt1.Rows[i]["LeaveTaken"].ToString();
                                if (Dt1.Rows[0]["LeaveEncashment"].ToString() == "1")
                                {
                                    chkLeave.Checked = true;
                                }
                                else
                                {
                                    chkLeave.Checked = false;
                                }
                            }
                        }
                        numMaxLeaves.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdLeaveSetting.CurrentCell.ColumnIndex == 5)
                    {
                       // FrmLeaveSetting_Activated("", e);
                        SW.SetFunctionalrights("HR", "Leave Settings");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeleteLeaveSetting(Convert.ToString(GrdLeaveSetting.CurrentRow.Cells[0].Value), "Delete");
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
                            Clear();
                            CmbLeaveType.Enabled = true;
                            CmbLeaveType.Focus();
                            SW.SWFormButtonStatus(this, "Save");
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

        private void GrdLeaveSetting_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLeaveSetting);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLeaveSetting_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLeaveSetting);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void numMaxLeaves_Validated(object sender, EventArgs e)
        {
            try
            {
                if (Convert.ToString(numMaxLeaves.Text) == "")
                {
                    numMaxLeaves.Text = "0";
                }
                if (numMaxLeaves.Value != 12)
                {
                    CmbLeaveTaken.Text = "Yearly";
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

        private void numPaidLeaves_Validated(object sender, EventArgs e)
        {
            try
            {
                if (Convert.ToString(numPaidLeaves.Text) == "")
                {
                    numPaidLeaves.Text = "0";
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

        private void numMinSevice_Validated(object sender, EventArgs e)
        {
            try
            {
                if (Convert.ToString(numMinSevice.Text) == "")
                {
                    numMinSevice.Text = "0";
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

        private void FrmLeaveSetting_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Leave Setting", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Leave Setting", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void txtShortName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (StrAction == "Update")
            {
                e.Handled = true;
            }
            else
            {
                if ((e.KeyChar != (char)Keys.Space))
                {
                    (e.KeyChar) = Char.ToUpper(e.KeyChar);
                    SW.SpaceValidate(txtShortName, e);
                    SW.charValidate(txtShortName, e);
                }
                else
                {
                    e.Handled = true;
                }
            }
        }

        private void txtShortName_Validated(object sender, EventArgs e)
        {
            if (txtShortName.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatData("tbl_leavesetting", "ShortName", txtShortName.Text) == false)
                    {
                        txtShortName.Text = "";
                        txtShortName.Focus();
                    }
                }
            }
        }

        private void CmbLeaveTaken_Validated(object sender, EventArgs e)
        {
            if (numMaxLeaves.Value != 12)
            {
                CmbLeaveTaken.Text = "Yearly";
            }
        }
    }
}
