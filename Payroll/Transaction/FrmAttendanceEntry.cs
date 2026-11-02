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
using System.IO;
using System.Diagnostics;
using C1.Win.C1FlexGrid;
using System.Data.OleDb;


namespace SWOT_MFG
{
    public partial class FrmAttendanceEntryMain : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        int IntIncNo;
        bool ChkFlag = true;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmAttendanceEntryMain()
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
            IntIncNo = SW.SWGetMaxCode("Tbl_AttandanceEntry", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
            TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo));
            TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccountYear.Text = MdlAuto.StrAccYear;
            TxtApprovedByCode.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
            TxtApprovedby.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtApprovedByCode.Text);
            if (TxtApprovedby.Text == "")
            {
                TxtApprovedby.Text = MdlAuto.StrUserName;
            }
        }

        private void FrmAttendanceEntry_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdAttendanceEntry);
                SW.SWRowHeaderNo(GrdAttendanceEntry);
                SW.SWGridColor(GrdAttEntry);
                SW.SWRowHeaderNo(GrdAttEntry);
                SW.SetFunctionalrights("HR", "Attendance Entry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                // FillGrid();
                TxtProjectCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmAttendanceEntry_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmAttendanceEntry_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Attendance Entry");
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
                case "ProjectMaster":
                    SW.SWComSearch("select distinct ProjectCode,ProjectName from Tbl_ProjectMaster", "ProjectMaster", "ProjectCode", "ProjectName", this, "", "Project Code", "Project Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "EmployeeMaster":
                    if (TxtDate.Text != "")
                    {

                        SW.SWComSearch("  select distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.SwapCardNo from Tbl_EmployeeMaster a  where a.WorkingStatus='Active' and a.WorkingLocation ='" + TxtSLocationCode.Text + "'", "EmployeeMaster", "a.EmployeeCode", "a.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "a.DesignationCode", "Designation Code", "a.SwapCardNo", "Swap Card No", "", "", "", "", "", "", "", 0, "");
                        // SW.SWComSearch("select distinct EmployeeCode,EmployeeName,DesignationCode,WorkingLocation from Tbl_EmployeeMaster where WorkingStatus='Active' and WorkingLocation =''", "EmployeeMaster", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "DesignationCode", "Designation Code", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "SEmployeeMaster":
                    if (TxtSDate.Text == "")
                    {
                        SW.SWComSearch("select distinct A.EmployeeCode,B.EmployeeName,b.SwapCardNo from Tbl_AttandanceEntry A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode", "SEmployeeMaster", "A.EmployeeCode", "B.EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "b.SwapCardNo", "Swap Card No", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        SW.SWComSearch("select distinct A.EmployeeCode,B.EmployeeName,b.SwapCardNo from Tbl_AttandanceEntry A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and AttandanceDate=Convert(Datetime,'" + TxtSDate.Text + "',103)", "SEmployeeMaster", "A.EmployeeCode", "B.EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "b.SwapCardNo", "Swap Card No", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
                case "Location":
                    SW.SWComSearch("select distinct a.WorkingLocation,b.LocationName from Tbl_EmployeeMaster a,Tbl_Location b where a.WorkingLocation=b.LocationCode", "Location", "a.WorkingLocation", "b.LocationName", this, "where", "Working Location", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtSLocationCode.Text = FrmView.listvar;
                    TxtSLocationName.Text = FrmView.ListSubVar;
                    break;
                case "ProjectMaster":
                    TxtProjectCode.Text = FrmView.listvar;
                    TxtProjectName.Text = FrmView.ListSubVar;
                    CmbAttendanceType.Focus();
                    break;

                case "EmployeeMaster":
                    int RowCount = GrdAttEntry.RowCount;
                    if ((GrdAttEntry.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdAttEntry, FrmView.listvar, 0))
                        {
                            RowCount = GrdAttEntry.RowCount;
                            GrdAttEntry.Rows.Add();
                            GrdAttEntry.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdAttEntry.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdAttEntry.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdAttEntry.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", FrmView.ListSubVar1);
                            GrdAttEntry.Rows[RowCount - 1].Cells[4].Value = TxtDate.Text;
                            GrdAttEntry.Rows[RowCount - 1].Cells[6].Value = TxtDate.Text;
                            GrdAttEntry.Rows[RowCount - 1].Cells[5].Selected = true;
                            GrdAttEntry.CurrentCell = GrdAttEntry.Rows[RowCount - 1].Cells[5];
                            GrdAttEntry.Rows[RowCount - 1].Cells[9].Value = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", FrmView.listvar);
                        }
                        else
                        {
                            MessageBox.Show("Employee Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdAttEntry, FrmView.listvar, 0))
                        {
                            GrdAttEntry.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdAttEntry.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdAttEntry.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdAttEntry.Rows[RowCount - 1].Cells[4].Value = TxtDate.Text;
                            GrdAttEntry.Rows[RowCount - 1].Cells[6].Value = TxtDate.Text;
                            GrdAttEntry.CurrentRow.Cells[3].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", FrmView.ListSubVar1);
                            GrdAttEntry.CurrentRow.Cells[5].Selected = true;
                            GrdAttEntry.CurrentCell = GrdAttEntry.CurrentRow.Cells[5];
                            GrdAttEntry.Rows[RowCount - 1].Cells[9].Value = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", FrmView.listvar);
                        }
                        else
                        {
                            MessageBox.Show("Employee Already Exists", SW.strCompanyName);
                        }
                    }
                    break;

                case "SEmployeeMaster":
                    TxtSEmployeeCode.Text = FrmView.listvar;
                    TxtSEmployeeName.Text = FrmView.ListSubVar;
                    GrdAttendanceEntry.Focus();
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertAttandanceEntry(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertAttandanceEntry(StrFlagtype);
            }
        }

        private void InsertAttandanceEntry(String Type)
        {
            int outstationemployee = 0;
            if (chkoutstationemployee.Checked == true)
            {
                outstationemployee = 1;
            }
            else
            {
                outstationemployee = 0;
            }
            if (StrAction == "Save")
            {
                if (SW.ChkRepeatDataTwo("Tbl_AttandanceEntry", "AttandanceDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd"), "OutStationemployee", outstationemployee.ToString ()) == false)
                {
                    TxtDate.Text = "";
                    TxtDate.Focus();
                    MessageBox.Show("Already Attendance Entry Processed", SW.strCompanyName);
                    return;
                }
                CodeGen();
            }
            if (Type == "Insert")
            {
                IntIncNo = SW.SWGetMaxCode("Tbl_AttandanceEntry", "IncNo", "", "AccountYear", MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo));
            }
            DataTable dt = new DataTable();
            DataTable dtData = new DataTable();
            DataTable dtallowcate = new DataTable();
            DataRow DtRow = null;

            dtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            dtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            dtData.Columns.Add(new DataColumn("AccountYear", typeof(String)));
            dtData.Columns.Add(new DataColumn("IncNo", typeof(Double)));
            dtData.Columns.Add(new DataColumn("ProjectCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("DesignationCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("AttandanceDate", typeof(String)));
            dtData.Columns.Add(new DataColumn("InTime", typeof(String)));
            dtData.Columns.Add(new DataColumn("OutTime", typeof(String)));
            dtData.Columns.Add(new DataColumn("InDate", typeof(String)));
            dtData.Columns.Add(new DataColumn("OutDate", typeof(String)));
            dtData.Columns.Add(new DataColumn("AttacdanceType", typeof(String)));
            dtData.Columns.Add(new DataColumn("ApprovedBy", typeof(String)));
            dtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            dtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            dtData.Columns.Add(new DataColumn("CreatedDate", typeof(String)));
            dtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            dtData.Columns.Add(new DataColumn("NoonType", typeof(String)));
            dtData.Columns.Add(new DataColumn("LocationName", typeof(String)));
            dtData.Columns.Add(new DataColumn("LocationCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("OutStationemployee", typeof(int)));
            dtData.Columns.Add(new DataColumn("MachineId", typeof(String)));


            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            for (int i = 0; i < GrdAttEntry.RowCount - 1; i++)
            {
                if (Convert.ToString(GrdAttEntry.Rows[i].Cells[5].Value) != "")
                {
                    DtRow = dtData.NewRow();
                    DtRow["EntryNo"] = TxtEntryNo.Text + '/' + MdlAuto.StrAccYear;
                    DtRow["EntryDate"] = TxtDate.Text;
                    DtRow["AccountYear"] = TxtAccountYear.Text;
                    DtRow["IncNo"] = IntIncNo;
                    DtRow["ProjectCode"] = TxtProjectCode.Text;
                    DtRow["EmployeeCode"] = Convert.ToString(GrdAttEntry.Rows[i].Cells[0].Value);
                    DtRow["DesignationCode"] = Convert.ToString(GrdAttEntry.Rows[i].Cells[2].Value);
                    DtRow["AttandanceDate"] = Convert.ToDateTime(TxtDate.Text).ToString("dd/MM/yyyy");
                    if (Convert.ToString(GrdAttEntry.Rows[i].Cells[5].Value) != "")
                    {
                        DtRow["InTime"] = Convert.ToDateTime(GrdAttEntry.Rows[i].Cells[5].Value).ToString("HH:mm");
                        DtRow["OutTime"] = Convert.ToDateTime(GrdAttEntry.Rows[i].Cells[7].Value).ToString("HH:mm");
                    }
                    else
                    {
                        DtRow["InTime"] = "";
                        DtRow["OutTime"] = "";
                    }
                    DtRow["InDate"] = Convert.ToDateTime(GrdAttEntry.Rows[i].Cells[4].Value).ToString("dd/MM/yyyy");
                    DtRow["OutDate"] = Convert.ToDateTime(GrdAttEntry.Rows[i].Cells[6].Value).ToString("dd/MM/yyyy");


                    if (Convert.ToString(GrdAttEntry.Rows[i].Cells[8].Value) == "")
                    {
                        DtRow["NoonType"] = "Full Time";
                    }
                    else if (Convert.ToString(GrdAttEntry.Rows[i].Cells[8].Value) == "FN")
                    {
                        DtRow["NoonType"] = "1st Half";
                    }
                    else if (Convert.ToString(GrdAttEntry.Rows[i].Cells[8].Value) == "AF")
                    {
                        DtRow["NoonType"] = "2nd Half";
                    }
                    DtRow["LocationName"] = TxtSLocationName.Text;
                    DtRow["LocationCode"] = TxtSLocationCode.Text;
                    DtRow["AttacdanceType"] = CmbAttendanceType.Text;
                    DtRow["ApprovedBy"] = TxtApprovedByCode.Text;
                    DtRow["Remarks"] = TxtRemarks.Text;
                    DtRow["UserId"] = MdlAuto.StrUserName;
                    DtRow["CreatedDate"] = EntryDate;
                    DtRow["SlNo"] = Convert.ToInt16(i + 1);
                    DtRow["OutStationemployee"] = outstationemployee;

                    DtRow["MachineId"] = Convert.ToString(GrdAttEntry.Rows[i].Cells[9].Value);
                    
                   
                    dtData.Rows.Add(DtRow);
                    dtallowcate = dtData;
                }
            }
            

            dt = BL.AttandanceEntryMain(TxtEntryNo.Text + '/' + TxtAccountYear.Text, dtallowcate, Type, CmbNoonType.Text, TxtSLocationName.Text, TxtSLocationCode.Text, outstationemployee);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("HR", "Attendance Entry");
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdAttEntry.Rows.Clear();
                TxtDate.Enabled = true;
                TxtSLocationName.Enabled = true;
                DTP1.Enabled = true;
                CodeGen();
                CmbAttendanceType.SelectedIndex = -1;
                TxtProjectCode.Focus();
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
                if (TxtApprovedby.Text == "")
                {
                    TxtApprovedby.Text = MdlAuto.StrUserName;
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdAttEntry))
                    {
                        int j = 0;
                        for (int i = 0; i < GrdAttEntry.RowCount - 1; i++)
                        {
                            if (Convert.ToString(GrdAttEntry.Rows[i].Cells[5].Value) != "" && Convert.ToString(GrdAttEntry.Rows[i].Cells[7].Value) != "")
                            {
                                j++;
                            }

                            if (Convert.ToString(GrdAttEntry.Rows[i].Cells[5].Value) != "")
                            {
                                if (Convert.ToString(GrdAttEntry.Rows[i].Cells[7].Value) == "")
                                {
                                    MessageBox.Show("Out time should not be empty");
                                    return;
                                }
                            }
                            if (Convert.ToString(GrdAttEntry.Rows[i].Cells[7].Value) != "")
                            {
                                if (Convert.ToString(GrdAttEntry.Rows[i].Cells[5].Value) == "")
                                {
                                    MessageBox.Show("In time should not be empty");
                                    return;
                                }
                            }
                        }

                        if (j == 0)
                        {
                            MessageBox.Show("In and out time should not be empty");
                            return;
                        }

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
                    SW.SetFunctionalrights("HR", "Attendance Entry");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtDate.Enabled = true;
                    TxtSLocationName.Enabled = true;
                    DTP1.Enabled = true;
                    CodeGen();
                    CmbAttendanceType.SelectedIndex = -1;
                    GrdAttEntry.Rows.Clear();
                    TxtProjectCode.Focus();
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

        private void TxtProjectCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("ProjectMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
                    FrmV.ShowDialog(this);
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

        private void TxtProjectCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    SW.VisibleF1Hlp(LblS1, LblHelp, 0);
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

        private void TxtProjectCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ProjectMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProjectCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ProjectMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtProjectCode_Leave(object sender, EventArgs e)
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

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (StrAction == "Save")
            //    {
            //        Callsearch("EmployeeMaster");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
            //        FrmV.ShowDialog(this);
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

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    if (StrAction == "Save")
            //    {
            //        SW.VisibleF1Hlp(LblS4, LblHelp, 0);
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

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (StrAction == "Save")
            //    {
            //        if (e.KeyCode != Keys.Escape)
            //        {
            //            int keyCode = (int)Keys.F1;
            //            if ((int)e.KeyCode == keyCode)
            //            {
            //                Callsearch("EmployeeMaster");
            //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
            //                FrmV.ShowDialog(this);
            //            }
            //            else
            //            {
            //                e.SuppressKeyPress = false;
            //                e.Handled = true;
            //            }
            //        }
            //        e.Handled = true;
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (StrAction == "Save")
            //    {
            //        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //        {
            //            Callsearch("EmployeeMaster");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
            //            FrmV.ShowDialog(this);
            //            e.Handled = true;
            //        }
            //        e.Handled = true;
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

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblHelp.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtEmployeeCode_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtEmployeeCode.Text != "")
            //    {
            //        if (TxtDate.Text != "")
            //        {
            //            if (StrAction == "Save")
            //            {
            //                if (SW.ChkRepeatDataTwo("Tbl_AttandanceEntry", "EmployeeCode", TxtEmployeeCode.Text, "AttandanceDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd")) == false)
            //                {
            //                    TxtEmployeeCode.Clear();
            //                    TxtEmployeeCode.Focus();
            //                    return;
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
        }

        private void TxtDate_Enter(object sender, EventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtDate);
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

        private void TxtDate_Leave(object sender, EventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtDate.Text != "")
            //    {
            //        if (StrAction == "Save")
            //        {
            //           // if (SW.ChkRepeatDataTwo("Tbl_AttandanceEntry", "LocationName", TxtSLocationName.Text, "AttandanceDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd")) == false)
            //                if (SW.ChkRepeatData("Tbl_AttandanceEntry", "AttandanceDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd")) == false)
            //            {
            //                TxtDate.Text = "";
            //                TxtDate.Focus();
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

            //try
            //{
            //    if (TxtDate.Text != "")
            //    {
            //        if (StrAction == "Save")
            //        {
            //            if (SW.ChkRepeatDataTwo("Tbl_AttandanceEntry", "EmployeeCode", TxtDate.Text, "AttandanceDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd")) == false)
            //            {
            //                TxtDate.Clear();
            //                TxtDate.Focus();
            //                return;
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
            if (TxtDate.Text.Length == 10)
            {
                if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
                {
                    MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
                    TxtDate.Clear();
                    return;
                }
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                string outstation = "";
                if (chkoutstationemployee.Checked == true)
                {
                    outstation = "1";
                }
                else
                {
                    outstation = "0";
                }
                if (TxtDate.Text != "" && chkoutstationemployee.Checked == true)
                {
                   
                    if (StrAction == "Save")
                    {

                        if (SW.ChkRepeatDataTwo("Tbl_AttandanceEntry", "AttandanceDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd"), "OutStationemployee", outstation) == false)
                        {
                            TxtDate.Text = "";
                            TxtDate.Focus();
                        }
                    }
                }

                else if (TxtDate.Text != "" && chkoutstationemployee.Checked == false)
                {
                    if (StrAction == "Save")
                    {

                        if (SW.ChkRepeatDataTwo("Tbl_AttandanceEntry", "AttandanceDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd"), "OutStationemployee", outstation) == false)
                        {
                            TxtDate.Text = "";
                            TxtDate.Focus();
                        }
                      
                        //if (SW.ChkRepeatDataTwo("Tbl_AttandanceEntry", "EmployeeCode", TxtEmployeeCode.Text, "AttandanceDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd")) == false)
                        //{
                        //    TxtDate.Clear();
                        //    TxtDate.Focus();
                        //    return;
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInTime_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (StrAction == "Save" || StrAction == "Update")
            //    {
            //        int keyascii = 0;
            //        keyascii = Convert.ToInt32(e.KeyChar);
            //        if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //        {
            //            if (SW.SWDateChar(keyascii) != 0)
            //            {
            //                e.Handled = true;
            //                SW.SWTime(keyascii, TxtInTime);
            //            }
            //            else
            //            {
            //                e.Handled = true;
            //            }
            //        }
            //        else
            //        {
            //            e.Handled = false;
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

        private void TxtOutTime_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (StrAction == "Save" || StrAction == "Update")
            //    {
            //        int keyascii = 0;
            //        keyascii = Convert.ToInt32(e.KeyChar);
            //        if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //        {
            //            if (SW.SWDateChar(keyascii) != 0)
            //            {
            //                e.Handled = true;
            //                SW.SWTime(keyascii, TxtOutTime);
            //            }
            //            else
            //            {
            //                e.Handled = true;
            //            }
            //        }
            //        else
            //        {
            //            e.Handled = false;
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

        private void TxtRemarks_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtRemarks_Leave(object sender, EventArgs e)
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

        private void FillGrid()
        {
            //GrdAttendanceEntry.Rows.Clear();
            //DataTable dt = new DataTable();
            //dt = BL.SelectAttendance1Main(MdlAuto.StrAccYear, "", "FillGridAttEntry");
            //if (dt.Rows.Count > 0)
            //{
            //    for (int i = 0; i < dt.Rows.Count; i++)
            //    {
            //        GrdAttendanceEntry.Rows.Add();
            //        GrdAttendanceEntry.Rows[i].Cells[0].Value = Convert.ToDateTime(dt.Rows[i]["AttandanceDate"].ToString()).ToString("dd/MM/yyyy");
            //        GrdAttendanceEntry.Rows[i].Cells[1].Value = dt.Rows[i]["AttacdanceType"].ToString();
            //        GrdAttendanceEntry.Rows[i].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["ApprovedBy"].ToString());
            //        GrdAttendanceEntry.Rows[i].Cells[3].Value = dt.Rows[i]["LocationCode"].ToString();
            //        GrdAttendanceEntry.Rows[i].Cells[4].Value = dt.Rows[i]["LocationName"].ToString();
            //    }
            //}
            //FlexAttenEntry.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectAttendance1Main(MdlAuto.StrAccYear, "", "FillGridAttEntry");
            if (dt.Rows.Count > 0)
            {
                FlexAttenEntry.DataSource = dt;
                SW.SWRowHeaderNocomp(FlexAttenEntry);

                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    FlexAttenEntry.Rows.Add();
                //    FlexAttenEntry[i + 1, 1] = Convert.ToDateTime(dt.Rows[i]["AttandanceDate"].ToString()).ToString("dd/MM/yyyy");
                //    FlexAttenEntry[i + 1, 2] = dt.Rows[i]["AttacdanceType"].ToString();
                //    FlexAttenEntry[i + 1, 3] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["ApprovedBy"].ToString());
                //    FlexAttenEntry[i + 1, 4] = dt.Rows[i]["LocationCode"].ToString();
                //    FlexAttenEntry[i + 1, 5] = dt.Rows[i]["LocationName"].ToString();
                //    FlexAttenEntry[i + 1, 6] = dt.Rows[i]["OutStationemployee"].ToString();
                //}
            }
            FlexAttenEntry.ClearFilter(1);
            FlexAttenEntry.ClearFilter(2);
            FlexAttenEntry.ClearFilter(3);
            FlexAttenEntry.ClearFilter(4);
            FlexAttenEntry.ClearFilter(5);
            SW.SWRowHeaderNocomp(FlexAttenEntry);

        }


        private void FillGrid1()
        {
           
            DataTable dt = new DataTable();
            dt = BL.SelectAttendance1Main(MdlAuto.StrAccYear, "", "FillGridAttEntry");
            if (dt.Rows.Count > 0)
            {
                FlexAttenEntry.DataSource = dt;
                SW.SWRowHeaderNocomp(FlexAttenEntry);
            }

        }

        private void TpAttandanceEntry_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpAttandanceEntry.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    //TxtSDate.Clear();
                    //TxtSEmployeeCode.Clear();
                    //TxtSEmployeeName.Clear();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        CodeGen();
                        GrdAttEntry.Rows.Clear();
                        StrAction = "Save";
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
            finally
            {
                //TheReader.Close();
                //con.Close();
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

        private void TxtSDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSDate, LblSDate, 0);
                LblSDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtSDate);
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

        private void TxtSDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDate.Text.Length == 10)
                {
                    String StrSql = "";
                    con = SW.SwotConnection();
                    con.Open();
                    StrSql = "Select Distinct AttandanceDate,AttacdanceType,ApprovedBy From Tbl_AttandanceEntry Where AttandanceDate=Convert(Datetime,'" + TxtSDate.Text + "',103)";
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    FlexAttenEntry.Rows.Count = 1;
                    if (TheReader.HasRows)
                    {
                        while (TheReader.Read())
                        {
                            //GrdAttendanceEntry.Rows.Add();
                            //GrdAttendanceEntry.Rows[row].Cells[0].Value = Convert.ToDateTime(TheReader["AttandanceDate"].ToString()).ToString("dd/MM/yyyy");
                            //GrdAttendanceEntry.Rows[row].Cells[1].Value = TheReader["AttacdanceType"].ToString();
                            //GrdAttendanceEntry.Rows[row].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["ApprovedBy"].ToString());
                            //row += 1;
                            int currentRow = FlexAttenEntry.Row;
                            FlexAttenEntry.Rows.Add();
                            FlexAttenEntry[currentRow, 1] = Convert.ToDateTime(TheReader["AttandanceDate"].ToString()).ToString("dd/MM/yyyy");
                            FlexAttenEntry[currentRow, 2] = TheReader["AttacdanceType"].ToString();
                            FlexAttenEntry[currentRow, 1] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["ApprovedBy"].ToString());
                            currentRow = 1;

                        }
                    }
                    TheReader.Close();
                    con.Close();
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

        private void SDTP_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSDate.Text = Convert.ToDateTime(SDTP.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SDTP_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDate.Text.Length == 10)
                {
                    String StrSql = "";
                    con = SW.SwotConnection();
                    con.Open();
                    StrSql = "Select Distinct AttandanceDate,AttacdanceType,ApprovedBy,LocationCode,LocationName From Tbl_AttandanceEntry Where AttandanceDate=Convert(Datetime,'" + TxtSDate.Text + "',103)";
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    int currentRow = 0;
                    GrdAttendanceEntry.Rows.Clear();
                    if (TheReader.HasRows)
                    {
                        while (TheReader.Read())
                        {
                            GrdAttendanceEntry.Rows.Add();
                            GrdAttendanceEntry.Rows[row].Cells[0].Value = Convert.ToDateTime(TheReader["AttandanceDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdAttendanceEntry.Rows[row].Cells[1].Value = TheReader["AttacdanceType"].ToString();
                            GrdAttendanceEntry.Rows[row].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["ApprovedBy"].ToString());
                            GrdAttendanceEntry.Rows[row].Cells[3].Value = TheReader["LocationCode"].ToString();
                            GrdAttendanceEntry.Rows[row].Cells[4].Value = TheReader["LocationName"].ToString();
                            row += 1;

                            //FlexAttenEntry.Rows.Add();
                            //FlexAttenEntry[currentRow, 1] = Convert.ToDateTime(TheReader["AttandanceDate"].ToString()).ToString("dd/MM/yyyy");
                            //FlexAttenEntry[currentRow, 2] = TheReader["AttacdanceType"].ToString();
                            //FlexAttenEntry[currentRow, 3] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["ApprovedBy"].ToString());
                            //FlexAttenEntry[currentRow, 4] = TheReader["LocationCode"].ToString();
                            //FlexAttenEntry[currentRow, 5] = TheReader["LocationName"].ToString();
                            //currentRow += 1;
                        }
                    }
                    TheReader.Close();
                    con.Close();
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

        private void TxtSEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SEmployeeMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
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

        private void TxtSEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSEmployeeCode, LblSHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SEmployeeMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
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

        private void TxtSEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SEmployeeMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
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

        private void TxtSEmployeeCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDate.Text != "" && TxtSEmployeeCode.Text != "")
                {
                    String StrSql = "";
                    con = SW.SwotConnection();
                    con.Open();
                    StrSql = "Select Distinct AttandanceDate,EmployeeCode From Tbl_AttandanceEntry Where EmployeeCode='" + TxtSEmployeeCode.Text + "' and AttandanceDate=Convert(Datetime,'" + TxtSDate.Text + "',103) order by AttandanceDate Desc";
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    GrdAttendanceEntry.Rows.Clear();
                    if (TheReader.HasRows)
                    {
                        while (TheReader.Read())
                        {
                            GrdAttendanceEntry.Rows.Add();
                            GrdAttendanceEntry.Rows[row].Cells[0].Value = Convert.ToDateTime(TheReader["AttandanceDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdAttendanceEntry.Rows[row].Cells[1].Value = TheReader["EmployeeCode"].ToString();
                            GrdAttendanceEntry.Rows[row].Cells[2].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["EmployeeCode"].ToString());
                            row += 1;
                        }
                    }
                    TheReader.Close();
                    con.Close();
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

        private void GrdAttendanceEntry_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdAttendanceEntry.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdAttendanceEntry.CurrentCell.ColumnIndex == 5)
                    {
                        FrmAttendanceEntry_Activated("", e);
                        SW.SetFunctionalrights("HR", "Attendance Entry");
                        StrAction = "Update";
                        
                        String EntryNo = SW.SWGetTblFld("EntryNo", "Tbl_AttandanceEntry", "AttacdanceType", Convert.ToString(GrdAttendanceEntry.CurrentRow.Cells[1].Value), "AttandanceDate", Convert.ToDateTime(GrdAttendanceEntry.CurrentRow.Cells[0].Value).ToString("yyyy/MM/dd"), "LocationCode", Convert.ToString(GrdAttendanceEntry.CurrentRow.Cells[3].Value));
                        //String EntryNo = SW.SWGet_Name("AttandanceDate", "Tbl_AttandanceEntry", "AttandanceDate", Convert.ToDateTime(GrdAttendanceEntry.CurrentRow.Cells[0].Value).ToString("yyyy/MM/dd"));
                        DisplayHtTable(EntryNo, "Select");
                        TpAttandanceEntry.SelectedTab = Add;
                        TxtDate.Enabled = false;
                        TxtSLocationName.Enabled = false;
                        DTP1.Enabled = false;
                        TxtProjectCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdAttendanceEntry.CurrentCell.ColumnIndex == 6)
                    {
                        FrmAttendanceEntry_Activated("", e);
                        SW.SetFunctionalrights("HR", "Attendance Entry");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            // String EntryNo = SW.SWGetTblFld("EntryNo", "Tbl_AttandanceEntry", "EmployeeCode", Convert.ToString(GrdAttendanceEntry.CurrentRow.Cells[1].Value), "AttandanceDate", Convert.ToDateTime(GrdAttendanceEntry.CurrentRow.Cells[0].Value).ToString("yyyy/MM/dd"), "", "");
                            String EntryNo = SW.SWGet_Name("EntryNo", "Tbl_AttandanceEntry", "AttandanceDate", Convert.ToDateTime(GrdAttendanceEntry.CurrentRow.Cells[0].Value).ToString("yyyy/MM/dd"));
                            DeleteDtData = BL.SelectAttandanceEntryMain(EntryNo, "Delete");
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

        private void GrdAttendanceEntry_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAttendanceEntry);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAttendanceEntry_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAttendanceEntry);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHtTable(String EntryNo, String Type)
        {
            //DataRow DtRow = null;
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectAttandanceEntryMain(EntryNo, Type);
            if (SelectDtData.Rows.Count > 0)
            {
                String[] StrEntryNo = SelectDtData.Rows[0]["EntryNo"].ToString().Split('/');
                TxtEntryNo.Text = StrEntryNo[0];
                TxtAccountYear.Text = StrEntryNo[1];
                TxtEntryDate.Text = Convert.ToDateTime(SelectDtData.Rows[0]["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                TxtProjectCode.Text = SelectDtData.Rows[0]["ProjectCode"].ToString();
                // TxtProjectName.Text = SW.SWGet_Name("ProjectName", "Tbl_ProjectMaster", "ProjectCode", SelectDtData.Rows[0]["ProjectCode"].ToString());
                TxtDate.Text = Convert.ToDateTime(SelectDtData.Rows[0]["AttandanceDate"].ToString()).ToString("dd/MM/yyyy");
                CmbAttendanceType.Text = SelectDtData.Rows[0]["AttacdanceType"].ToString();
                TxtApprovedByCode.Text = SelectDtData.Rows[0]["ApprovedBy"].ToString();
                TxtApprovedby.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[0]["ApprovedBy"].ToString());
                if (TxtApprovedby.Text == "")
                {
                    TxtApprovedby.Text = MdlAuto.StrUserName;
                }

                TxtRemarks.Text = SelectDtData.Rows[0]["Remarks"].ToString();
                CmbNoonType.Text = SelectDtData.Rows[0]["NoonType"].ToString();
                TxtSLocationName.Text = SelectDtData.Rows[0]["LocationName"].ToString();
                TxtSLocationCode.Text = SelectDtData.Rows[0]["LocationCode"].ToString();
                string  outstationcandy = "";
                outstationcandy = SelectDtData.Rows[0]["OutStationemployee"].ToString();
                if (outstationcandy == "1")
                {
                    chkoutstationemployee.Checked = true  ;
                }
                else
                {
                    chkoutstationemployee.Checked = false ;

                }
                GrdAttEntry.Rows.Clear();
                //int rows = 0;
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdAttEntry.Rows.Add();
                    GrdAttEntry.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    GrdAttEntry.Rows[i].Cells[1].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmployeeCode"].ToString());
                    GrdAttEntry.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["DesignationCode"].ToString();
                    GrdAttEntry.Rows[i].Cells[3].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", SelectDtData.Rows[i]["DesignationCode"].ToString());

                    GrdAttEntry.Rows[i].Cells[4].Value = Convert.ToDateTime(SelectDtData.Rows[i]["InDate"]).ToString("dd/MM/yyyy");
                    GrdAttEntry.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["InTime"].ToString();
                    GrdAttEntry.Rows[i].Cells[6].Value = Convert.ToDateTime(SelectDtData.Rows[i]["OutDate"]).ToString("dd/MM/yyyy");
                    GrdAttEntry.Rows[i].Cells[7].Value = SelectDtData.Rows[i]["OutTime"].ToString();

                    GrdAttEntry.Rows[i].Cells[9].Value = SelectDtData.Rows[i]["MachineId"].ToString();


                    GrdAttEntry.Rows[i].Cells[8].Value = SelectDtData.Rows[i]["NoonType"].ToString();
                    if (Convert.ToString(GrdAttEntry.Rows[i].Cells[8].Value) == "Full Time")
                    {
                        GrdAttEntry.Rows[i].Cells[8].Value = "";
                    }
                    else if (Convert.ToString(GrdAttEntry.Rows[i].Cells[8].Value) == "1st Half")
                    {
                        GrdAttEntry.Rows[i].Cells[8].Value = "FN";
                    }
                    else if (Convert.ToString(GrdAttEntry.Rows[i].Cells[8].Value) == "2nd Half")
                    {
                        GrdAttEntry.Rows[i].Cells[8].Value = "AF";
                    }
                    //rows++;
                }
            }

        }

        private void GrdAttEntry_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAttEntry.CurrentCell.ColumnIndex == 0)
                {
                    if (TxtSLocationName.Text != "")
                    {
                        if (TxtDate.Text != "")
                        {
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Select Date", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select LocationName", SW.strCompanyName);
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

        private void GrdAttEntry_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAttEntry.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = true;
                }
                if (GrdAttEntry.RowCount > 1)
                {
                    LblDeleteRow.Visible = true;
                }
                else
                {
                    LblDeleteRow.Visible = false;
                }
                LblInsertRow.Visible = true;

                if (Convert.ToString(GrdAttEntry.CurrentRow.Cells[0].Value) == "" || GrdAttEntry.CurrentRow.Cells[0].Value == null)
                {
                    GrdAttEntry.CurrentRow.Cells[2].ReadOnly = true;
                    GrdAttEntry.CurrentRow.Cells[3].ReadOnly = true;
                }
                else
                {
                    GrdAttEntry.CurrentRow.Cells[2].ReadOnly = false;
                    GrdAttEntry.CurrentRow.Cells[3].ReadOnly = false;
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

        private void GrdAttEntry_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = true;
                LblInsertRow.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAttEntry_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAttEntry, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdAttEntry.CurrentCell.ColumnIndex == 0)
                    {
                        if (TxtDate.Text != "")
                        {
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Select Date", SW.strCompanyName);
                        }
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdAttEntry);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdAttEntry.Rows.Insert(GrdAttEntry.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdAttEntry);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAttEntry_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdAttEntry.CurrentCell.ColumnIndex == 0)
                    {
                        if (TxtDate.Text != "")
                        {
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Select Date", SW.strCompanyName);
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

        private void GrdAttEntry_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAttEntry);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAttEntry_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdAttEntry);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAttEntry_Validated(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    for (int i = 0; i < GrdAttEntry.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GrdAttEntry.Rows[i].Cells[0].Value) != "")
                        {
                            if (TxtDate.Text != "")
                            {

                                if (SW.ChkRepeatDataTwo("Tbl_AttandanceEntry", "EmployeeCode", Convert.ToString(GrdAttEntry.Rows[i].Cells[0].Value), "AttandanceDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd")) == false)
                                {
                                    GrdAttEntry.Rows[i].Cells[0].Value = "";
                                    GrdAttEntry.Rows[i].Cells[0].Value = "";
                                    return;
                                }
                            }
                        }
                    }
                }
                // if(GrdAttEntry.Rows[i].Cells[0].Value)
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDate_TextChanged(object sender, EventArgs e)
        {
            if (TxtDate.Text.Length == 10)
            {
                if (Convert.ToDateTime(TxtDate.Text) > SW.SWDateNow())
                {
                    MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
                    TxtDate.Clear();
                    return;
                }
            }
        }

        private void FrmAttendanceEntry_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Attendance Entry", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Attendance Entry", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtSDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSLocationName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
            FrmV.ShowDialog(this);
        }

        private void TxtSLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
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

        private void TxtSLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AttendanceEntry");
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

        private void TxtSLocationName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp3.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp3.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAttendanceEntry_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
        }

        private void GrdAttEntry_Validating(object sender, CancelEventArgs e)
        {
            //if (TxtRemarks.Text != "")
            //{
            SubTotal();
            //}currentrow
        }

        private void SubTotal()
        {
            //for (int i = 0; i < GrdAttEntry.RowCount ; i++)
            //{
            //    if (!string.IsNullOrEmpty(Convert.ToString((GrdAttEntry.Rows[i].Cells[4].Value))) && !string.IsNullOrEmpty(Convert.ToString((GrdAttEntry.Rows[i].Cells[5].Value))))
            //{
            //        DateTime inTime = Convert.ToDateTime(GrdAttEntry.Rows[i].Cells[4].Value);
            //        DateTime outtime = Convert.ToDateTime(GrdAttEntry.Rows[i].Cells[5].Value);
            //        TimeSpan total = Convert.ToDateTime(outtime) - Convert.ToDateTime(inTime);
            //        int total1 = Convert.ToInt16(total.Hours);
            //        if (total1 < 0)
            //        {
            //            MessageBox.Show("OutTime should be Greater Then InTime ", CompanyName);
            //            GrdAttEntry.Rows[i].Cells[5].Value = "";
            //        }
            //    }
            //}
        }

        private void TxtSLocationName_Validated(object sender, EventArgs e)
        {

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtSLocationCode.Text != "")
            {
                if (TxtDate.Text != "")
                {
                    DataTable dt = new DataTable();
                    if (chkoutstationemployee.Checked == true)
                    {
                        dt = BL.SelectAttendance1Main(TxtDate.Text, TxtSLocationCode.Text, "EmpMasteroutstation");
                        if (dt.Rows.Count == 0)
                        {
                            MessageBox.Show("No Records Found For OutStation Employees");
                        }
                    }
                    else
                    {
                        dt = BL.SelectAttendance1Main(TxtDate.Text, TxtSLocationCode.Text, "EmpMaster");
                    }
                    GrdAttEntry.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdAttEntry.Rows.Add();
                            GrdAttEntry.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
                          //  GrdAttEntry.Rows[i].Cells[0].Value = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                            GrdAttEntry.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
                            GrdAttEntry.Rows[i].Cells[2].Value = dt.Rows[i]["DesignationCode"].ToString();
                            GrdAttEntry.Rows[i].Cells[3].Value = dt.Rows[i]["DesignationName"].ToString();
                            GrdAttEntry.Rows[i].Cells[4].Value = Convert.ToDateTime(dt.Rows[i]["InDate"]).ToString("dd/MM/yyyy");
                            GrdAttEntry.Rows[i].Cells[5].Value = dt.Rows[i]["InTime"].ToString();
                            GrdAttEntry.Rows[i].Cells[6].Value = Convert.ToDateTime(dt.Rows[i]["OutDate"]).ToString("dd/MM/yyyy");
                            GrdAttEntry.Rows[i].Cells[7].Value = dt.Rows[i]["OutTime"].ToString();
                            GrdAttEntry.Rows[i].Cells[9].Value = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                           
                        }
                    }


                }
                else
                {
                    MessageBox.Show("Date should not be empty", SW.strCompanyName);
                }
            }
            else
            {
                MessageBox.Show("Location Name should not be empty", SW.strCompanyName);
            }
        }

        private void FlexAttenEntry_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int currentRow = FlexAttenEntry.Row;
                if (currentRow >= 1)
                {
                    if (FlexAttenEntry.MouseRow > 0)
                    {
                        if (Convert.ToString(FlexAttenEntry[currentRow, 1]) != "")
                        {
                            if (FlexAttenEntry.ColSel == 7)
                            {
                                FrmAttendanceEntry_Activated("", e);
                                SW.SetFunctionalrights("HR", "Attendance Entry");
                                StrAction = "Update";
                                String EntryNo = SW.SWGetTblFld("EntryNo", "Tbl_AttandanceEntry", "AttacdanceType", Convert.ToString(FlexAttenEntry[currentRow, 2]), "AttandanceDate", Convert.ToDateTime(FlexAttenEntry[currentRow, 1]).ToString("yyyy/MM/dd"),"","");//, "OutStationemployee", Convert.ToString(FlexAttenEntry[currentRow, 6]));
                                //String EntryNo = SW.SWGetTblFld("AttandanceDate", "Tbl_AttandanceEntry", "AttandanceDate", Convert.ToDateTime(GrdAttendanceEntry.CurrentRow.Cells[0].Value).ToString("yyyy/MM/dd"));
                                DisplayHtTable(EntryNo, "Select");
                                TpAttandanceEntry.SelectedTab = Add;
                                TxtDate.Enabled = false;
                                TxtSLocationName.Enabled = false;
                                DTP1.Enabled = false;
                                TxtProjectCode.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                            }
                            else if (FlexAttenEntry.ColSel == 8)
                            {
                                FrmAttendanceEntry_Activated("", e);
                                SW.SetFunctionalrights("HR", "Attendance Entry");
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allowed", CompanyName);
                                    return;
                                }
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    // String EntryNo = SW.SWGetTblFld("EntryNo", "Tbl_AttandanceEntry", "EmployeeCode", Convert.ToString(GrdAttendanceEntry.CurrentRow.Cells[1].Value), "AttandanceDate", Convert.ToDateTime(GrdAttendanceEntry.CurrentRow.Cells[0].Value).ToString("yyyy/MM/dd"), "", "");
                                    String EntryNo = SW.SWGet_Name("EntryNo", "Tbl_AttandanceEntry", "AttandanceDate", Convert.ToDateTime(FlexAttenEntry[currentRow, 1]).ToString("yyyy/MM/dd"));
                                    DeleteDtData = BL.SelectAttandanceEntryMain(EntryNo, "Delete");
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

        private void GrdAttEntry_RowValidated(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdAttEntry_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdAttEntry.CurrentRow.Cells[5].Value) != "" && Convert.ToString(GrdAttEntry.CurrentRow.Cells[7].Value) != "")
                {
                    DateTime In = Convert.ToDateTime(GrdAttEntry.CurrentRow.Cells[4].Value);
                    DateTime Out = Convert.ToDateTime(GrdAttEntry.CurrentRow.Cells[6].Value);
                    DateTime intime = Convert.ToDateTime(GrdAttEntry.CurrentRow.Cells[5].Value);
                    DateTime outtime = Convert.ToDateTime(GrdAttEntry.CurrentRow.Cells[7].Value);
                    TimeSpan ts = new TimeSpan(intime.Hour, intime.Minute, intime.Second);
                    TimeSpan ts1 = new TimeSpan(outtime.Hour, outtime.Minute, outtime.Second);
                    In = In + ts;
                    Out = Out + ts1;
                    if (In > Out)
                    {
                        MessageBox.Show("Out time should be greater then in time");
                        GrdAttEntry.CurrentRow.Cells[7].Value = "";
                        return;
                    }
                }

                if (Convert.ToDateTime(GrdAttEntry.CurrentRow.Cells[4].Value.ToString()) != Convert.ToDateTime(GrdAttEntry.CurrentRow.Cells[6].Value.ToString()))
                {
                    DateTime d = Convert.ToDateTime(GrdAttEntry.CurrentRow.Cells[4].Value.ToString());
                    DateTime dd = d.AddDays(+1);
                    if (dd != Convert.ToDateTime(GrdAttEntry.CurrentRow.Cells[6].Value.ToString()))
                    {
                        MessageBox.Show("Punch date allowed extra one day");
                        GrdAttEntry.CurrentRow.Cells[6].Value = GrdAttEntry.CurrentRow.Cells[4].Value;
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

        private void BtnDwnload_Click(object sender, EventArgs e)
        {
            if (TxtSLocationCode.Text != "")
            {
                if (TxtDate.Text != "")
                {
                    SaveFileDialog sfd = new SaveFileDialog();
                    sfd.Filter = "Excel (*.xls)|*.xls";
                    if (sfd.ShowDialog() == DialogResult.OK)
                    {
                        DataTable dt = new DataTable();
                        dt = BL.SelectAttendance1Main(TxtDate.Text, TxtSLocationCode.Text, "EmpMaster");
                        GrdAttEntry.Rows.Clear();
                        if (dt.Rows.Count > 0)
                        {
                            int ColumnsCount = dt.Columns.Count;
                            // load excel, and create a new workbook
                            Microsoft.Office.Interop.Excel.Application Excel = new Microsoft.Office.Interop.Excel.Application();
                            Microsoft.Office.Interop.Excel.Range excelCellrange;
                            Excel.Workbooks.Add();

                            // single worksheet
                            Microsoft.Office.Interop.Excel._Worksheet Worksheet = Excel.ActiveSheet;

                            object[] Header = new object[ColumnsCount];

                            // column headings               
                            for (int i = 0; i < ColumnsCount; i++)
                                Header[i] = dt.Columns[i].ColumnName;

                            Microsoft.Office.Interop.Excel.Range HeaderRange = Worksheet.get_Range((Microsoft.Office.Interop.Excel.Range)(Worksheet.Cells[1, 1]), (Microsoft.Office.Interop.Excel.Range)(Worksheet.Cells[1, ColumnsCount]));
                            HeaderRange.Value = Header;
                            HeaderRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.GreenYellow);
                            HeaderRange.Font.Bold = true;

                            // DataCells
                            int RowsCount = dt.Rows.Count;
                            object[,] Cells = new object[RowsCount, ColumnsCount];

                            for (int j = 1; j < RowsCount; j++)
                            {
                                for (int i = 0; i < ColumnsCount; i++)
                                {
                                    Cells[j - 1, i] = dt.Rows[j][i];
                                    Worksheet.Cells[j, 1].NumberFormat = "@";
                                    Worksheet.Cells[j, 6].NumberFormat = "hh:mm:ss";
                                    Worksheet.Cells[j, 8].NumberFormat = "hh:mm:ss";
                                }
                            }


                            Worksheet.get_Range((Microsoft.Office.Interop.Excel.Range)(Worksheet.Cells[2, 1]), (Microsoft.Office.Interop.Excel.Range)(Worksheet.Cells[RowsCount + 1, ColumnsCount])).Value = Cells;
                            excelCellrange = Worksheet.Range[Worksheet.Cells[1, 1], Worksheet.Cells[RowsCount, ColumnsCount]];
                            excelCellrange.EntireColumn.AutoFit();
                            Worksheet.SaveAs(sfd.FileName);
                            Excel.Quit();
                            releaseObject(Worksheet);
                            releaseObject(Excel);
                            System.Diagnostics.Process.Start(sfd.FileName);
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Date should not be empty", SW.strCompanyName);
                }
            }
            else
            {
                MessageBox.Show("Location Name should not be empty", SW.strCompanyName);
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text != "")
                {
                    if (TxtDate.Text != "")
                    {
                        if (StrAction == "Save")
                        {
                            if (SW.ChkRepeatDataTwo("Tbl_AttandanceEntry", "AttandanceDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd"), "LocationName", TxtSLocationName.Text) == false)
                            {
                                return;
                            }
                        }

                        OpenFileDialog openFileDialog1 = new OpenFileDialog();
                        DialogResult result = openFileDialog1.ShowDialog();

                        if (result == DialogResult.OK) // Test result.
                        {
                            string file = openFileDialog1.FileName;
                            String filename = DialogResult.ToString();

                            OleDbConnection oledbConn = new OleDbConnection();
                            if (Path.GetExtension(file) == ".xls")
                            {
                                oledbConn = new OleDbConnection(@"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + file + ";" + "Extended Properties='Excel 12.0 Xml;HDR=YES;IMEX=1;';");
                            }
                            else if (Path.GetExtension(file) == ".xlsx")
                            {
                                oledbConn = new OleDbConnection(@"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + file + ";Extended Properties='Excel 12.0;HDR=YES;IMEX=1;';");
                            }
                            oledbConn.Open();
                           DataTable dt1 = oledbConn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);

                           string sheetName = dt1.Rows[0]["TABLE_NAME"].ToString();
                            /**/
                            DataTable dt = new DataTable();
                            OleDbCommand cmd = new OleDbCommand(); ;
                            OleDbDataAdapter oleda = new OleDbDataAdapter();

                            cmd.Connection = oledbConn;
                            cmd.CommandType = CommandType.Text;
                            cmd.CommandText = "SELECT * FROM [" + sheetName + "]";
                            oleda = new OleDbDataAdapter(cmd);
                            oleda.Fill(dt);
                            oledbConn.Close();

                            GrdAttEntry.Rows.Clear();
                            DataTable Olddata = new DataTable();
                            Olddata = BL.SelectAttendance1Main(TxtDate.Text, TxtSLocationCode.Text, "EmpMaster");


                            DataView dataView = new DataView();
                            DataTable Validate = new DataTable();
                            dataView = Olddata.AsDataView();
                            string Indate = "";
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    dataView.RowFilter = "EmployeeCode='" + (string)dt.Rows[i]["EmployeeCode"] + "'";

                                    if (dataView.Count == 0)
                                    {
                                        MessageBox.Show("This employee code does not exist : " + (string)dt.Rows[i]["EmployeeCode"], SW.strCompanyName);
                                        return;
                                    }
                                    else if (dataView.Count > 1)
                                    {
                                        MessageBox.Show("dulicate employee code exist : " + (string)dt.Rows[i]["EmployeeCode"], SW.strCompanyName);
                                        return;
                                    }
                                    else
                                    {
                                        Validate = dataView.ToTable();
                                        if (Convert.ToString(dt.Rows[i]["InDate"]) != "" && Convert.ToString(dt.Rows[i]["OutDate"]) != "")
                                        {
                                            if (Convert.ToDateTime(dt.Rows[i]["InDate"]).ToString("dd/MM/yyyy") != TxtDate.Text)
                                            {
                                                MessageBox.Show("Incorrect In date.employee code : " + (string)dt.Rows[i]["EmployeeCode"], SW.strCompanyName);
                                                return;
                                            }
                                            if (TxtDate.Text != Convert.ToDateTime(dt.Rows[i]["OutDate"]).ToString("dd/MM/yyyy"))
                                            {
                                                DateTime d = Convert.ToDateTime(TxtDate.Text);
                                                DateTime dd = d.AddDays(+1);
                                                if (dd != Convert.ToDateTime(dt.Rows[i]["OutDate"]))
                                                {
                                                    MessageBox.Show("Punch date allowed extra one day.Employee Code : " + (string)dt.Rows[i]["EmployeeCode"]);
                                                    return;
                                                }
                                            }
                                        }
                                        else
                                        {
                                            MessageBox.Show("In date and out date should not be empty.employee code : " + (string)dt.Rows[i]["EmployeeCode"], SW.strCompanyName);
                                            return;
                                        }

                                        GrdAttEntry.Rows.Add();
                                        GrdAttEntry.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"];
                                        GrdAttEntry.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"];
                                        GrdAttEntry.Rows[i].Cells[2].Value = dt.Rows[i]["DesignationCode"];
                                        GrdAttEntry.Rows[i].Cells[3].Value = dt.Rows[i]["DesignationName"];
                                        GrdAttEntry.Rows[i].Cells[4].Value = TxtDate.Text;
                                        GrdAttEntry.Rows[i].Cells[5].Value = dt.Rows[i]["InTime"];
                                        GrdAttEntry.Rows[i].Cells[6].Value = Convert.ToDateTime(dt.Rows[i]["OutDate"]).ToString("dd/MM/yyyy");
                                        GrdAttEntry.Rows[i].Cells[7].Value = dt.Rows[i]["OutTime"];
                                    }
                                }
                            }
                        }
                        else
                        {
                            MessageBox.Show("Date should not be empty", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Name should not be empty", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void releaseObject(object obj)
        {
            try
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(obj);
                obj = null;
            }
            catch (Exception ex)
            {
                obj = null;
                MessageBox.Show("Exception Occured while releasing object " + ex.ToString());
            }
            finally
            {
                GC.Collect();
            }
        }
    }

}
