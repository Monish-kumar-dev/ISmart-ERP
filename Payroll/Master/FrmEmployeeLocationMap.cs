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
    public partial class FrmEmpLocMap : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IncNo;

        DataTable dt = new DataTable();

        public FrmEmpLocMap()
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

        public void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_EmpLocMap", "IncNo", "", "", MdlAuto.StrAccYear, "");
            TxtEntNo.Text = Convert.ToString(String.Format("{0:D4}", IncNo));
            TxtAccyear.Text = MdlAuto.StrAccYear;
            TxtEntDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtEffDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }   

        private void FrmDesignation_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdEmpLocMap);
                SW.SWRowHeaderNo(GrdEmpLocMap);
                SW.SetFunctionalrights("HR", "Employee Location Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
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
                SW.SetFunctionalrights("HR", "Employee Location Mapping");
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
                case "Employee":
                   // SW.SWComSearch("select distinct a.EmployeeCode,a.EmployeeName,b.DepartmentName,c.LocationName,SwapCardNo from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b,Tbl_Location c where a.DepartmentCode=b.DepartmentCode and a.WorkingLocation=c.LocationCode and a.WorkingStatus='Active'", "Employee", "a.EmployeeCode", "a.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "b.DepartmentName", "Department Name", "c.LocationName", "Location Name", "a.SwapCardNo", "SwapCard No", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct a.SwapCardNo,a.EmployeeName,b.DepartmentName,c.LocationName,a.EmployeeCode from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b,Tbl_Location c where a.DepartmentCode=b.DepartmentCode and a.WorkingLocation=c.LocationCode and a.WorkingStatus='Active'", "Employee", "a.SwapCardNo", "a.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "b.DepartmentName", "Department Name", "c.LocationName", "Location Name", "a.EmployeeCode", "Empid", "", "", "", "", "", 0, "");

                    break;
                case "Location":
                    SW.SWComSearch("select LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "EmpMap":
                    SW.SWComSearch("select distinct a.EntryNo,a.EmpCode,b.EmployeeName,a.Department,a.EffectiveDate from Tbl_EmpLocMap a,Tbl_EmployeeMaster b where a.EmpCode=b.EmployeeCode", "EmpMap", " a.EntryNo", "a.EmpCode", this, "where", "Entry No", "Employee Code", "Asc", "b.EmployeeName", "Employee Name", "a.Department", "Department", "a.EffectiveDate", "Effective Date", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Employee":
                    TxtEmpCode.Text = FrmView.listvar;
                    TxtEmpName.Text = FrmView.ListSubVar;
                    TxtDepart.Text = FrmView.ListSubVar1;
                    TxtCurLoc.Text = FrmView.ListSubVar2;
                    TxtEmpId.Text = FrmView.ListSubVar3;
                    break;

                case "Location":
                    TxtTranLocCode.Text = FrmView.listvar;
                    TxtTranLoc.Text = FrmView.ListSubVar;
                    if (TxtCurLoc.Text == TxtTranLoc.Text)
                    {
                        MessageBox.Show("This Location Is Used CurrentLocation", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtTranLoc.Clear();
                        TxtTranLoc.Focus();
                    }
                    else
                    {
                        TxtTranLoc.Text = FrmView.ListSubVar;
                    }
                    
                    break;

                case "EmpMap":
                    TxtSLocation.Text = FrmView.ListSubVar;

                    break;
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
            dt = BL.EmpLocMap(TxtEntNo.Text, TxtEntDate.Text, TxtEmpId.Text, TxtDepart.Text, TxtCurLoc.Text, TxtTranLocCode.Text, TxtEffDate.Text, TxtRemark.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, TxtEntNo.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Employee Location Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtEmpCode.Focus();
                FillGrid();
                CodeGen();
                TxtTranLocCode.Clear();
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
                if (TxtEntNo.Text == "")
                {
                    MessageBox.Show("Designation Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEntNo.Focus();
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
                    SW.SetFunctionalrights("HR", "Employee Location Mapping");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    TxtEmpCode.Focus();
                    TxtTranLocCode.Clear();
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



        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                //TxtSLocation.Clear();
                GrdEmpLocMap.Rows.Clear();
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

        public void DisplayHeaderTable(String EntNo, String FlagType)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectEmpLocMap(EntNo, "Select");
            if (dt.Rows.Count > 0)
            {
                TxtEntNo.Text = dt.Rows[0]["EntryNo"].ToString();
                TxtEntDate.Text = Convert.ToDateTime(dt.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                // TxtEmployeeCode1.Text = SW.SWGet_NameTwo("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtEmployeeCode.Text, "EmployeeName", TxtEmployeeName.Text);
             
               // TxtEmpCode.Text = dt.Rows[0]["EmpCode"].ToString();
                TxtEmpCode.Text = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[0]["EmpCode"].ToString());
                TxtDepart.Text = dt.Rows[0]["Department"].ToString();
                TxtCurLoc.Text = dt.Rows[0]["CurrentLocation"].ToString();
                TxtTranLoc.Text = dt.Rows[0]["TransToLocation"].ToString();
                TxtEffDate.Text = Convert.ToDateTime(dt.Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy");
                TxtRemark.Text = dt.Rows[0]["Remarks"].ToString();
                TxtEmpId.Text = dt.Rows[0]["EmpCode"].ToString();

            }
        }


     
        private void GrdDesignation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEmpLocMap);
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
                SW.SWRowHeaderNo(GrdEmpLocMap);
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
            GrdEmpLocMap.Rows.Clear();
            DataTable dtf = new DataTable();
            dtf = BL.SelectEmpLocMap("", "Fill");
            if (dtf.Rows.Count > 0)
            {
                //GrdEmpLocMap.AutoGenerateColumns = false;
                //GrdEmpLocMap.DataSource = dtf;
                //SW.SWRowHeaderNo(GrdEmpLocMap);

                for (int i = 0; i < dtf.Rows.Count; i++)
                {
                    GrdEmpLocMap.Rows.Add();
                    GrdEmpLocMap.Rows[i].Cells[0].Value = dtf.Rows[i]["EntryNo"].ToString();
                    //GrdEmpLocMap.Rows[i].Cells[1].Value = dtf.Rows[i]["EmpCode"].ToString();
                    GrdEmpLocMap.Rows[i].Cells[1].Value = SW.SWGet_Name("SwapcardNo", "Tbl_EmployeeMaster", "EmployeeCode", dtf.Rows[i]["EmpCode"].ToString());
                    GrdEmpLocMap.Rows[i].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dtf.Rows[i]["EmpCode"].ToString());
                    GrdEmpLocMap.Rows[i].Cells[3].Value = dtf.Rows[i]["Department"].ToString();
                    GrdEmpLocMap.Rows[i].Cells[4].Value = Convert.ToDateTime(dtf.Rows[i]["EffectiveDate"]).ToString("dd/MM/yyyy");
                }
            }
            else
            {
                GrdEmpLocMap.DataSource = dtf;
                GrdEmpLocMap.Refresh();
            }

        }


        private void FillGrid1()
        {
            DataTable dtf = new DataTable();
            dtf = BL.SelectEmpLocMap("", "ShowAll");
            if (dtf.Rows.Count > 0)
            {
                GrdEmpLocMap.AutoGenerateColumns = false;
                GrdEmpLocMap.DataSource = dtf;
                SW.SWRowHeaderNo(GrdEmpLocMap);
 
            }
            else
            {
                GrdEmpLocMap.DataSource = dtf;
                GrdEmpLocMap.Refresh();
            }
        }

        private void FrmDesignation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Designation", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Designation", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

       

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEntDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEffDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtEntDate);
                    }
                    else
                    {
                        e.Handled = false;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEffDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtEffDate);
                    }
                    else
                    {
                        e.Handled = false;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpLocMap");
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

        private void TxtEmpCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpLocMap");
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

        private void TxtEmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpLocMap");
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

        private void TxtTranLoc_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpLocMap");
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

        private void TxtTranLoc_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTranLoc_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTranLoc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpLocMap");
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

        private void TxtTranLoc_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpLocMap");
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

        private void GrdEmpLocMap_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdEmpLocMap.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("HR", "Employee Location Mapping");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtEntNo.Text = Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[0].Value);
                        TxtEmpCode.Text = Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[1].Value);
                        TxtEmpName.Text = Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[2].Value);
                        TxtDepart.Text = Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[3].Value);
                        TxtEffDate.Text = Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[4].Value);
                        DisplayHeaderTable(Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[0].Value), "Select");
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdEmpLocMap.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("HR", "Employee Location Mapping");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectEmpLocMap(Convert.ToString(GrdEmpLocMap.CurrentRow.Cells[0].Value), "Delete");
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

        private void TxtSLocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EmpMap");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpLocMap");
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

        private void TxtSLocation_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_Leave(object sender, EventArgs e)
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

        private void TxtSLocation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EmpMap");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpLocMap");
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

        private void TxtSLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EmpMap");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpLocMap");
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

        private void TxtSLocation_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocation.Text != "")
                {
                    //GrdEmpLocMap.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectEmpLocMap(FrmView.listvar, "Select1");
                    if (dt.Rows.Count > 0)
                    {
                        
                        GrdEmpLocMap.AutoGenerateColumns = false;
                        GrdEmpLocMap.DataSource = dt;
                        SW.SWRowHeaderNo(GrdEmpLocMap);

                        //for (int i = 0; i < dt.Rows.Count; i++)
                        //{
                        //    GrdEmpLocMap.Rows.Add();
                        //    GrdEmpLocMap.Rows[i].Cells[0].Value = dt.Rows[i]["EntryNo"].ToString();
                        //    GrdEmpLocMap.Rows[i].Cells[1].Value = dt.Rows[i]["EmpCode"].ToString();
                        //    GrdEmpLocMap.Rows[i].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmpCode"].ToString());
                        //    GrdEmpLocMap.Rows[i].Cells[3].Value = dt.Rows[i]["Department"].ToString();
                        //    GrdEmpLocMap.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["EffectiveDate"]).ToString("dd/MM/yyyy");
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

       
    }
}
