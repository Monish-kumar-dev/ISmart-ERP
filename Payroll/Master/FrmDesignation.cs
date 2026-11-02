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
    public partial class FrmDesignation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, TmpInc;

        DataTable dt = new DataTable();

     
      

        public FrmDesignation()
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

        private void AutoDesignationCode()
        {
            if (StrAction == "Save" || StrAction == "Update")
            {
                
                string TmpStr;
                DataTable Dt1 = new DataTable();
                Dt1 = BL.DeleteDesignationMaster("", "MaxDesCode");
                if (Dt1.Rows.Count > 0)
                {
                    TmpStr = Dt1.Rows[0]["INCNO"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String DepCode = "DS" + TmpInc;
                        TxtDesignationCode.Text = DepCode.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String DepCode = "DS" + TmpInc.ToString();
                        TxtDesignationCode.Text = DepCode.ToString();
                    }
                }             
            }
        }       

        private void FrmDesignation_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdDesignation);
                SW.SWRowHeaderNo(GrdDesignation);
                SW.SetFunctionalrights("HR", "Designation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                AutoDesignationCode();
                CmbGrade.Focus();
                Digit();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDesignation_KeyPress(object sender, KeyPressEventArgs e)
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
                //SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDesignation_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Designation");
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
                case "DesignationMaster":
                    String StrSql = "", Where = "Where";
                    if (CmbSDepartmentName.Text == "")
                    {
                        StrSql = "Select Distinct DesignationCode,DesignationName,GradeName From Tbl_DesignationMaster";
                        Where = "";
                    }
                    else
                    {
                        String DepartmentCode = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", CmbSDepartmentName.Text);
                        StrSql = "Select Distinct DesignationCode,DesignationName,GradeName From Tbl_DesignationMaster Where DepartmentCode='" + DepartmentCode + "'";
                    }
                    SW.SWComSearch(StrSql, "DesignationMaster", "DesignationCode", "DesignationName", this, "" + Where + "", "Designation Code", "Designation Name", "Asc", "GradeName", "Grade Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Department":
                    SW.SWComSearch("select distinct DepartmentCode from Tbl_DesignationMaster", "DesignationMaster", "DesignationCode", "DesignationName", this, "", "Designation Code", "Designation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "DesignationMaster":
                    TxtSDesignationCode.Text = FrmView.listvar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertDesignation(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertDesignation(StrFlagtype);
            }
        }

        private void InsertDesignation(String Type)
        {
            if (Type == "Insert")
            {
                AutoDesignationCode();
            }
           int Eligibility = 0;
           if (ChkEligible.Checked == true)
           {
               Eligibility = 1;
           }
           else
           {
               Eligibility = 0;
           }
            dt.Rows.Clear();

            dt = BL.DesignationMaster(txtDepartmentcode.Text, TxtDesignationCode.Text, TxtDesignationName.Text,txtGradeCode.Text,CmbGrade.Text,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, TmpInc, TxtMobEliAmt.Text, CmbAmtWages.Text, TxtInsAmt.Text, Eligibility);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Designation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                AutoDesignationCode();
                CmbGrade.Focus();
                Digit();
                TxtMobEliAmt.Enabled = true;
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
                if (TxtDesignationCode.Text == "")
                {
                    MessageBox.Show("Designation Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtDesignationCode.Focus();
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
                    SW.SetFunctionalrights("HR", "Designation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    AutoDesignationCode();
                    CmbGrade.Focus();
                    Digit();
                    TxtMobEliAmt.Enabled = true;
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

        private void TxtDesignationCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtDesignationCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtDesignationCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDesignationCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text) == false)
                        {
                            TxtDesignationCode.Text = "";
                            TxtDesignationCode.Focus();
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

        private void TxtDesignationName_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxtDesignationName.Text != "")
                //{
                //    if (StrAction == "Save")
                //    {
                //        if (SW.ChkRepeatData("Tbl_DesignationMaster", "DesignationName", TxtDesignationName.Text) == false)
                //        {
                //            TxtDesignationName.Text = "";
                //            TxtDesignationName.Focus();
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

        private void TxtSDesignationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DesignationMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DesignationMaster");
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

        private void TxtSDesignationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSDesignationCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesignationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DesignationMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DesignationMaster");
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

        private void TxtSDesignationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DesignationMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DesignationMaster");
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

        private void TxtSDesignationCode_Leave(object sender, EventArgs e)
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

        private void TxtSDesignationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDesignationCode.Text != "")
                {
                    //GrdDesignation.Rows.Clear();
                    CmbSDepartmentName.Text = "";
                    DataTable Dt = new DataTable();
                    if (CmbSDepartmentName.Text == "")
                    {
                        Dt = BL.DeleteDesignationMaster(TxtSDesignationCode.Text, "Select1");
                    }
                    else
                    {
                        String DepartmentCode = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", CmbSDepartmentName.Text);
                        Dt = BL.selectDesignationMaster(TxtSDesignationCode.Text, DepartmentCode, "Select");
                    }
                    if (Dt.Rows.Count > 0)
                    {
                        GrdDesignation.AutoGenerateColumns = false;
                        GrdDesignation.DataSource = Dt;
                        SW.SWRowHeaderNo(GrdDesignation);

                       /* for (int i = 0; i < Dt.Rows.Count; i++)
                        {
                            GrdDesignation.Rows.Add();
                            string DepartName = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Dt.Rows[i]["DepartmentCode"].ToString());
                            GrdDesignation.Rows[i].Cells[0].Value = DepartName;
                            GrdDesignation.Rows[i].Cells[1].Value = Dt.Rows[i]["DesignationCode"].ToString();
                            GrdDesignation.Rows[i].Cells[2].Value = Dt.Rows[i]["DesignationName"].ToString();
                            GrdDesignation.Rows[i].Cells[3].Value = Dt.Rows[i]["GradeName"].ToString();
                        }*/
                    }

                    //    con = SW.SwotConnection();
                    //    con.Open();
                    //    String StrSql = "";
                    //    if (CmbSDepartmentName.Text == "")
                    //    {
                    //        StrSql = "Select DepartmentCode,DesignationCode,DesignationName,GradeName From Tbl_DesignationMaster Where DesignationCode='" + TxtSDesignationCode.Text + "'";
                    //    }
                    //    else
                    //    {
                    //                  StrSql = "Select DepartmentCode,DesignationCode,DesignationName,GradeName From Tbl_DesignationMaster Where DesignationCode='" + TxtSDesignationCode.Text + "' and DepartmentCode='" + DepartmentCode + "'";
                    //    }
                    //    cmd = new SqlCommand(StrSql, con);
                    //    TheReader = cmd.ExecuteReader();
                    //    int row = 0;
                    //    if (TheReader.HasRows)
                    //    {
                    //        GrdDesignation.Rows.Clear();
                    //        while (TheReader.Read())
                    //        {
                    //            GrdDesignation.Rows.Add();
                    //            string DepartName = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                    //            GrdDesignation.Rows[row].Cells[0].Value = DepartName;
                    //            GrdDesignation.Rows[row].Cells[1].Value = TheReader["DesignationCode"].ToString();
                    //            GrdDesignation.Rows[row].Cells[2].Value = TheReader["DesignationName"].ToString();
                    //            GrdDesignation.Rows[row].Cells[3].Value = TheReader["GradeName"].ToString();
                    //            row += 1;
                    //        }
                    //    }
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
                TxtSDesignationCode.Clear();
                CmbSDepartmentName.SelectedIndex = -1;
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

        public void DisplayHt(String DesignationCode)
        {
            DesignationCode = Convert.ToString(GrdDesignation.CurrentRow.Cells[1].Value);
            dt=BL.DeleteDesignationMaster(DesignationCode,"Select");
            if(dt.Rows.Count>0)
            {
                TxtInsAmt.Text = dt.Rows[0]["InsAmount"].ToString();
                TxtMobEliAmt.Text = dt.Rows[0]["MobileAmt"].ToString();
                CmbAmtWages.Text = dt.Rows[0]["AttendanceWages"].ToString();

                if ((dt.Rows[0]["ChkMobileEligible"]).ToString() == "")
                {
                    ChkEligible.Checked = false;
                }
                //int chk =Convert.ToInt32(dt.Rows[0]["ChkMobileEligible"]);

                else if (Convert.ToInt32(dt.Rows[0]["ChkMobileEligible"]) == 1)
                {
                    ChkEligible.Checked = true;
                }
                else if (Convert.ToInt32(dt.Rows[0]["ChkMobileEligible"]) == 0)
                {
                    ChkEligible.Checked = false;
                }
            }
        }

        public void Digit()
        {
            TxtInsAmt.Text = "0.00";
            TxtMobEliAmt.Text = "0.00";
        }

        private void GrdDesignation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdDesignation.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdDesignation.CurrentCell.ColumnIndex == 4)
                    {
                        FrmDesignation_Activated("", e);
                        SW.SetFunctionalrights("HR", "Designation");
                        String StrDepartmentName="",StrGradeName = "";
                        CmbDepartment.Items.Clear();
                        DataTable Dt = new DataTable();
                        Dt = BL.DeleteDepartmentMaster("", "EditFill");

                        if (Dt.Rows.Count > 0)
                        {
                            StrDepartmentName = Dt.Rows[0]["DepartmentName"].ToString();
                        }
                        if (StrDepartmentName != "" && StrDepartmentName != null)
                        {
                            CmbDepartment.Items.Add(StrDepartmentName);
                        }

                        Dt = BL.SelectGradeMaster("", "EditFill");
                        if (Dt.Rows.Count > 0)
                        {
                            StrGradeName = Dt.Rows[0]["GradeName"].ToString();
                        }
                        if (StrGradeName != "" && StrGradeName != null)
                        {
                            CmbGrade.Items.Add(StrGradeName);
                        }
                        
                        StrAction = "Update";
                        DisplayHt(Convert.ToString(GrdDesignation.CurrentRow.Cells[1].Value));
                        CmbDepartment.Text = (Convert.ToString(GrdDesignation.CurrentRow.Cells[0].Value));

                        CmbGrade.Text = (Convert.ToString(GrdDesignation.CurrentRow.Cells[3].Value));
                        
                        txtDepartmentcode.Text = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", Convert.ToString(GrdDesignation.CurrentRow.Cells[0].Value));
                        TxtDesignationCode.Text = Convert.ToString(GrdDesignation.CurrentRow.Cells[1].Value);
                        TxtDesignationName.Text = Convert.ToString(GrdDesignation.CurrentRow.Cells[2].Value);
                        TmpInc = SW.SWGet_Name("IncNo", "Tbl_DesignationMaster", "DesignationCode", TxtDesignationCode.Text);
                        TxtDesignationName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdDesignation.CurrentCell.ColumnIndex == 5)
                    {
                        FrmDesignation_Activated("", e);
                        SW.SetFunctionalrights("HR", "Designation");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This DesignationCode", "Tbl_EmployeeMaster", "DesignationCode", Convert.ToString(GrdDesignation.CurrentRow.Cells[1].Value), "", "", "Employee Master"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.DeleteDesignationMaster(Convert.ToString(GrdDesignation.CurrentRow.Cells[1].Value), "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                SW.SWCntrlsClear(this);
                                SW.SWFormButtonStatus(this, "Save");
                                AutoDesignationCode();
                                FillGrid();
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

        private void GrdDesignation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDesignation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDesignation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDesignation);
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
            //GrdDesignation.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.DeleteDesignationMaster("", "EditFill");
            if (SelectDtData.Rows.Count > 0)
            {
                GrdDesignation.AutoGenerateColumns = false;
                GrdDesignation.DataSource = SelectDtData;
                SW.SWRowHeaderNo(GrdDesignation);

                /*for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdDesignation.Rows.Add();
                    string DepartName = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", SelectDtData.Rows[i]["DepartmentCode"].ToString());
                    GrdDesignation.Rows[i].Cells[0].Value = DepartName;
                    GrdDesignation.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["DesignationCode"].ToString();
                    GrdDesignation.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["DesignationName"].ToString();
                    GrdDesignation.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["GradeName"].ToString();
                }*/
            }
            else
            {
                GrdDesignation.DataSource = SelectDtData;
                GrdDesignation.Refresh();
            }
        }


        private void FillGrid1()
        {
             
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.DeleteDesignationMaster("", "ShowAll");
            if (SelectDtData.Rows.Count > 0)
            {
                GrdDesignation.AutoGenerateColumns = false;
                GrdDesignation.DataSource = SelectDtData;
                SW.SWRowHeaderNo(GrdDesignation);

                
            }
            else
            {
                GrdDesignation.DataSource = SelectDtData;
                GrdDesignation.Refresh();
            }
        }

        private void cmbDepartment_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrDepartmentName = "";
                CmbDepartment.Items.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.DeleteDepartmentMaster("", "ShowAll");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        StrDepartmentName = Dt.Rows[i]["DepartmentName"].ToString();
                        if (StrDepartmentName != "" && StrDepartmentName != null)
                        {
                            CmbDepartment.Items.Add(StrDepartmentName);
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

        private void cmbDepartment_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbDepartment.Text != "")
                {
                    txtDepartmentcode.Text = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", CmbDepartment.Text);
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



        private void ComboDepartmentName_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrDepartmentName = "", StrDepartmentCode = "";
                CmbSDepartmentName.Items.Clear();
                DataTable Dt = new DataTable();
                DataTable Dt1 = new DataTable();
                Dt = BL.DeleteDesignationMaster("", "EditFill");
                if (Dt.Rows.Count > 0)
                {
                    StrDepartmentCode = Dt.Rows[0]["DepartmentCode"].ToString();
                }
                Dt1 = BL.DeleteDepartmentMaster(StrDepartmentCode, "EditFill");
                if (Dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt1.Rows.Count; i++)
                    {
                        StrDepartmentName = Dt1.Rows[i]["DepartmentName"].ToString();
                        if (StrDepartmentName != "" && StrDepartmentName != null)
                        {
                            CmbSDepartmentName.Items.Add(StrDepartmentName);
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

        private void ComboDepartmentName_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                string DepartCode = "", DepartName="";
                //GrdDesignation.Rows.Clear();
                DataTable Dt = new DataTable();              
                DepartCode = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", CmbSDepartmentName.Text);
                if (TxtSDesignationCode.Text == "")
                {
                    Dt = BL.selectDesignationMaster("",DepartCode, "Select");
                }
                else
                {
                    Dt = BL.selectDesignationMaster(TxtSDesignationCode.Text, DepartCode, "Select");
                }
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        //GrdDesignation.Rows.Add();
                        //DataTable Dt1 = new DataTable();
                        //Dt1 = BL.DeleteDepartmentMaster(Dt.Rows[i]["DepartmentCode"].ToString(), "Select");
                        //if (Dt1.Rows.Count > 0)
                        //{
                        //    DepartName = Dt1.Rows[0]["DepartmentName"].ToString();
                        //}
                        GrdDesignation.AutoGenerateColumns = false;
                        GrdDesignation.DataSource = Dt;
                        SW.SWRowHeaderNo(GrdDesignation);

                        //GrdDesignation.Rows[i].Cells[0].Value = DepartName;
                        //GrdDesignation.Rows[i].Cells[1].Value = Dt.Rows[i]["DesignationCode"].ToString();
                        //GrdDesignation.Rows[i].Cells[2].Value = Dt.Rows[i]["DesignationName"].ToString();
                        //GrdDesignation.Rows[i].Cells[3].Value = Dt.Rows[i]["GradeName"].ToString();


                    }
                }


                //con = SW.SwotConnection();
                //con.Open();
                //string DepartCode = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", CmbSDepartmentName.Text);
                //String StrSql = "";
                //if (TxtSDesignationCode.Text == "")
                //{
                //    StrSql = "Select DepartmentCode,DesignationCode,DesignationName From Tbl_DesignationMaster Where DepartmentCode='" + DepartCode + "'";
                //}
                //else
                //{
                //    StrSql = "Select DepartmentCode,DesignationCode,DesignationName From Tbl_DesignationMaster Where DepartmentCode='" + DepartCode + "' and DesignationCode='" + TxtSDesignationCode.Text+ "'";
                //}
                //cmd = new SqlCommand(StrSql, con);
                //TheReader = cmd.ExecuteReader();
                //int row = 0;
                //if (TheReader.HasRows)
                //{
                //    GrdDesignation.Rows.Clear();
                //    while (TheReader.Read())
                //    {
                //        GrdDesignation.Rows.Add();
                //        string DepartName = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                //        GrdDesignation.Rows[row].Cells[0].Value = DepartName;
                //        GrdDesignation.Rows[row].Cells[1].Value = TheReader["DesignationCode"].ToString();
                //        GrdDesignation.Rows[row].Cells[2].Value = TheReader["DesignationName"].ToString();
                //        row += 1;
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

        private void CmbGrade_KeyDown(object sender, KeyEventArgs e)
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

        private void CmbGrade_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmDesignation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Designation", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Designation", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void CmbGrade_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbGrade.Text != "")
                {
                    txtGradeCode.Text = SW.SWGet_Name("GradeCode", "Tbl_Grade", "GradeName", CmbGrade.Text);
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

        private void CmbGrade_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrGradeName = "";
                CmbGrade.Items.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.SelectGradeMaster("", "EditFill");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        StrGradeName = Dt.Rows[i]["GradeName"].ToString();

                        if (StrGradeName != "" && StrGradeName != null)
                        {
                            CmbGrade.Items.Add(StrGradeName);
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

        private void TxtMobEliAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtMobEliAmt.Text,e);
        }

        private void TxtInsAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtInsAmt.Text, e);
        }

        private void ChkEligible_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkEligible.Checked == true)
            {
                TxtMobEliAmt.Enabled = false;
            }
            else
            {
                TxtMobEliAmt.Enabled = true;
            }
        }     
    }
}
