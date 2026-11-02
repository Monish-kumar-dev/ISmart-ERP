using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;


namespace SWOT_MFG
{
    public partial class FrmDepartment : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, TmpInc;
        
        DataTable dt = new DataTable();

       
        
       

        public FrmDepartment()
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

        private void AutoDepartmentCode()
        {
            if (StrAction == "Save" || StrAction == "Update")
            {
                
                string TmpStr;
                DataTable Dt1 = new DataTable();
                Dt1 = BL.DeleteDepartmentMaster("", "MaxDpCode");
                if (Dt1.Rows.Count > 0)
                {
                    TmpStr = Dt1.Rows[0]["INCNO"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String DepCode = "DP" + TmpInc;
                        TxtDepartmentCode.Text = DepCode.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String DepCode = "DP" + TmpInc.ToString();
                        TxtDepartmentCode.Text = DepCode.ToString();
                    }
                }
            }
        }       

        private void FrmDepartment_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdDeprtment);
                SW.SWRowHeaderNo(GrdDeprtment);
                SW.SetFunctionalrights("HR", "Department");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.DeleteDepartmentMaster("", "DepartmentAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtDepartmentName, DtSelect);
                //*****//
                FillGrid();
                AutoDepartmentCode();
                TxtDepartmentCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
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
                SW.SetFunctionalrights("HR", "Department");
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
                case "DepartmentMaster":
                    SW.SWComSearch("select distinct DepartmentCode,DepartmentName,DivisionName from Tbl_DepartmentMaster", "DepartmentMaster", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Asc", "DivisionName", "Division Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "DepartmentMaster":
                    TxtSDepartmentCode.Text = FrmView.listvar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertDepartment(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertDepartment(StrFlagtype);
            }
        }

        private void InsertDepartment(String Type)
        {
            if (Type == "Insert")
            {
                AutoDepartmentCode();
            }
            dt.Rows.Clear();

            dt = BL.DepartmentMaster(TxtDepartmentCode.Text, TxtDepartmentName.Text,txtDivsionCode.Text,CmbDivision.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, TmpInc);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Department");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.DeleteDepartmentMaster("", "DepartmentAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtDepartmentName, DtSelect);
                //*****//
                FillGrid();
                AutoDepartmentCode();
                TxtDepartmentCode.Focus();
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
                if (TxtDepartmentCode.Text == "")
                {
                    MessageBox.Show("Department Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtDepartmentCode.Focus();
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
                    SW.SetFunctionalrights("HR", "Department");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    AutoDepartmentCode();
                    TxtDepartmentCode.Focus();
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

        private void TxtDepartmentCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                    {
                        e.Handled = false;
                    }
                    else
                    {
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

        private void TxtDepartmentCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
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

        private void TxtDepartmentCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDepartmentCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_DepartmentMaster", "DepartmentCode", TxtDepartmentCode.Text) == false)
                        {
                            TxtDepartmentCode.Text = "";
                            TxtDepartmentCode.Focus();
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

        private void TxtDepartmentName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDepartmentName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_DepartmentMaster", "DepartmentName", TxtDepartmentName.Text) == false)
                        {
                            TxtDepartmentName.Text = "";
                            TxtDepartmentName.Focus();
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

        private void TxtSDepartmentCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DepartmentMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepartmentMaster");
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

        private void TxtSDepartmentCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSDepartmentCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDepartmentCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DepartmentMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepartmentMaster");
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

        private void TxtSDepartmentCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DepartmentMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepartmentMaster");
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

        private void TxtSDepartmentCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDepartmentCode.Text != "")
                {
                   // GrdDeprtment.Rows.Clear();
                    DataTable SelectDtData = new DataTable();
                    SelectDtData=BL.DeleteDepartmentMaster (TxtSDepartmentCode.Text,"Select");
                    if (SelectDtData.Rows.Count > 0)
                    {
                        GrdDeprtment.AutoGenerateColumns = false;
                        GrdDeprtment.DataSource = SelectDtData;
                        SW.SWRowHeaderNo(GrdDeprtment);

                        //for (int i = 0; i < SelectDtData.Rows.Count; i++)
                        //{
                        //    GrdDeprtment.Rows.Add();
                        //    GrdDeprtment.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["DepartmentCode"].ToString();
                        //    GrdDeprtment.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["DepartmentName"].ToString();
                        //    GrdDeprtment.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["DivisionName"].ToString();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSDepartmentCode.Clear();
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

        private void GrdDeprtment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdDeprtment.CurrentCell.ColumnIndex == 3)
                    {
                        FrmDepartment_Activated("", e);
                        SW.SetFunctionalrights("HR", "Department");
                        StrAction = "Update";
                        TxtDepartmentCode.Text = Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value);
                        TxtDepartmentName.Text = Convert.ToString(GrdDeprtment.CurrentRow.Cells[1].Value);
                        CmbDivision.Text = Convert.ToString(GrdDeprtment.CurrentRow.Cells[2].Value);
                        TmpInc = SW.SWGet_Name("IncNo", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartmentCode.Text);
                        TxtDepartmentName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdDeprtment.CurrentCell.ColumnIndex == 4)
                    {
                        FrmDepartment_Activated("", e);
                        SW.SetFunctionalrights("HR", "Department");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This DepartmentCode", "Tbl_DesignationMaster", "DepartmentCode", Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value), "", "", "Designation Master"))
                        {
                            if (SW.ChkReverseData("This DepartmentCode", "Tbl_EmployeeMaster", "DepartmentCode", Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value), "", "", "Employee Master"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteDepartmentMaster(Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value), "Delete");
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
                                        DtSelect = BL.DeleteDepartmentMaster("", "DepartmentAutoComplete");
                                        SW.SWSetAutoCompleteTextBox(TxtDepartmentName, DtSelect);
                                        //*****//
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    SW.SWCntrlsClear(this);
                                    SW.SWFormButtonStatus(this, "Save");
                                    AutoDepartmentCode();
                                    FillGrid();
                                }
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

        private void GrdDeprtment_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDeprtment);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeprtment_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDeprtment);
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
            //GrdDeprtment.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.DeleteDepartmentMaster("", "EditFill");
            if (SelectDtData.Rows.Count > 0)
            {
                GrdDeprtment.AutoGenerateColumns = false;
                GrdDeprtment.DataSource = SelectDtData;
                SW.SWRowHeaderNo(GrdDeprtment);

                /*for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdDeprtment.Rows.Add();
                    GrdDeprtment.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["DepartmentCode"].ToString();
                    GrdDeprtment.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["DepartmentName"].ToString();
                    GrdDeprtment.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["DivisionName"].ToString();
                }*/
            }
            else
            {
                GrdDeprtment.DataSource = SelectDtData;
                GrdDeprtment.Refresh();
            }
        }

        private void FillGrid1()
        {
            //GrdDeprtment.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.DeleteDepartmentMaster("", "ShowAll");
            if (SelectDtData.Rows.Count > 0)
            {
                GrdDeprtment.AutoGenerateColumns = false;
                GrdDeprtment.DataSource = SelectDtData;
                SW.SWRowHeaderNo(GrdDeprtment);                
            }
            else
            {
                GrdDeprtment.DataSource = SelectDtData;
                GrdDeprtment.Refresh();
            }
        }

        private void FrmDepartment_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Department", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Department", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void CmbDivision_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbDivision.Text != "")
                {
                    txtDivsionCode.Text = SW.SWGet_Name("DivisionCode", "Tbl_Division", "DivisionName", CmbDivision.Text);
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

        private void CmbDivision_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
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

        private void CmbDivision_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void CmbDivision_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrGradeName = "";
                DataTable Dt = new DataTable();
                Dt = BL.DivisionSelect("", "ShowAll");
                CmbDivision.Items.Clear();
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        StrGradeName = Dt.Rows[i]["DivisionName"].ToString();
                        if (StrGradeName != "" && StrGradeName != null)
                        {
                            CmbDivision.Items.Add(StrGradeName);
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
    }
}
