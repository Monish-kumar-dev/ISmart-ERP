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
    public partial class FrmRotationalShift : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();
        DataTable DtAllocatetmp = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;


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
        int IncNo;

        public FrmRotationalShift()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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
                if (TxtShiftCode.Text == "")
                {
                    //MessageBox.Show("UOM Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    //TxtShiftCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (FlxGrdRotatioansft.Rows.Count == 1)
                        {
                            MessageBox.Show("Employee code should not be empty");
                            return;
                        }

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            CodeGen();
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                Insert(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                Insert(StrFlagtype);
            }
        }

        public void DisplayHeaderTable(String ShiftCode, String Type)
        {
            int CurrentRow = GrdRotatShift.Row;
            DataTable dt = new DataTable();
            dt = BL.SelectRotationalShift(ShiftCode, "Select", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, TxtDepartmentCode.Text);
            if (dt.Rows.Count > 0)
            {
                TxtShiftCode.Text = dt.Rows[0]["RotationalShiftCode"].ToString();
                TxtFromDate.Text = Convert.ToDateTime(dt.Rows[0]["FromDate"].ToString()).ToString("dd/MM/yyyy");
                TxtToDate.Text = Convert.ToDateTime(dt.Rows[0]["ToDate"].ToString()).ToString("dd/MM/yyyy");
                Txtshift.Text = dt.Rows[0]["ShiftCode"].ToString();
                TxtshiftName.Text = dt.Rows[0]["ShiftName"].ToString();
                Txtstarttime.Text = dt.Rows[0]["StartTime"].ToString();
                txtEndTime.Text = dt.Rows[0]["EndTime"].ToString();
                TxttotalWork.Text = dt.Rows[0]["TotalWorkingTime"].ToString();
                //TxtDepartmentCode.Text = Convert.ToString(GrdShift.CurrentRow.Cells[4].Value);
                //TxtDepartmentName.Text = Convert.ToString(GrdShift.CurrentRow.Cells[5].Value);
                TxtDepartmentCode.Text = Convert.ToString(GrdRotatShift[CurrentRow, 5]);
                TxtDepartmentName.Text = Convert.ToString(GrdRotatShift[CurrentRow, 6]);
            }
            dt = BL.SelectRotationalShift(ShiftCode, "UpdateCategory", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, TxtDepartmentCode.Text);
            if (dt.Rows.Count > 0)
            {
                bool chk = false;
                for (int i = 0; i < checkListEmployeeType.Items.Count; i++)
                {
                    chk = dt.AsEnumerable().Where(d => d.Field<string>("EmployeeCategory").Equals(Convert.ToString(checkListEmployeeType.Items[i]))).Count() > 0;
                    if (chk)
                    {
                        checkListEmployeeType.SetItemChecked(i, true);
                    }
                }
            }
        }


        public void DisplayDtTable(String ShiftCode, String Type)
        {
            DataTable dt = new DataTable();
            FlxGrdRotatioansft.Rows.Count = 1;
            dt = BL.SelectRotationalShift(ShiftCode, "SelectDt", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, TxtDepartmentCode.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxGrdRotatioansft.Rows.Add();
                    FlxGrdRotatioansft[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                    FlxGrdRotatioansft[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                    FlxGrdRotatioansft[i + 1, 3] = true;
                }
                SW.SWRowHeaderNocomp(FlxGrdRotatioansft);
            }
        }



        private void Insert(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProcessDate", typeof(string)));

            DataTable DateList = new DataTable();
            DateList = BL.SelectRotationalShift("", "CheckDate1", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, TxtDepartmentCode.Text);

            for (int j = 0; j < DateList.Rows.Count; j++)
            {
                for (int i = 0; i < FlxGrdRotatioansft.Rows.Count - 1; i++)
                {
                    if (Convert.ToInt16(FlxGrdRotatioansft[i + 1, 4]) == 1)
                    {
                        DRow = DtData.NewRow();
                        DRow["EmployeeCode"] = Convert.ToString(FlxGrdRotatioansft[i + 1, 1]);
                        DRow["ProcessDate"] = Convert.ToDateTime(DateList.Rows[j]["Date"]).ToString("dd/MM/yyyy");
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
            }



            dt = BL.RotationalShift(TxtShiftCode.Text, TxtToDate.Text, Txtshift.Text, SWOT_MFG.MdlAuto.StrUserName,
               (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtShiftCode.Text, Type, DtAllocate, TxtFromDate.Text, TxtDepartmentCode.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Rotational Shift Allocation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtShiftCode.Focus();
                checkListEmployeeType.Enabled = true;
                ChkCat.Enabled = true;
                FlxGrdRotatioansft.Rows.Count = 1;
                TxtFromDate.Enabled = true;
                TxtToDate.Enabled = true;
                DTP1.Enabled = true;
                DTP2.Enabled = true;
                TxtshiftName.Enabled = true;
                TxtDepartmentName.Enabled = true;
                ChkCat.Checked = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        //private void FillGrid(string Type)
        //{
        //    //GrdRotatShift.Rows.Count = 1;
        //    //GrdRotatShift.Rows.Fixed = 1;

        //    //GrdRotatShift[0, 0] = "Entry No";
        //    //GrdRotatShift[0, 1] = "From Date";
        //    //GrdRotatShift[0, 2] = "To Date";
        //    //GrdRotatShift[0, 3] = "Shift Name";
        //    //GrdRotatShift[0, 4] = "Department Code";
        //    //GrdRotatShift[0, 5] = "Department Name";
        //    //GrdRotatShift[0, 6] = "Edit";
        //    //GrdRotatShift[0, 7] = "Edit";

        //    //GrdRotatShift.Rows.Count = 1;
        //    DataTable dt = new DataTable();
        //    if (Type == "CurrentMonth")
        //    {
        //        dt = BL.SelectRotationalShift("", "CurrentMonth", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, "");
        //    }
        //    if (Type == "All")
        //    {
        //        dt = BL.SelectRotationalShift("", "All", DtAllocatetmp, "", "", "");
        //    }
        //    else if (Type == "Get")
        //    {
        //        dt = BL.SelectRotationalShift(TxtShiftId.Text, "Get", DtAllocatetmp, "", "", TxtDeptId.Text);
        //    }
        //    else
        //    {
        //        dt = BL.SelectRotationalShift("", "Fill", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, "");
        //    }
        //    if (dt.Rows.Count > 0)
        //    {
        //        //for (int i = 0; i < dt.Rows.Count; i++)
        //        //{
        //        //    GrdShift.Rows.Add();
        //        //    GrdShift.Rows[i].Cells[0].Value = dt.Rows[i]["RotationalShiftCode"].ToString();
        //        //    GrdShift.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["FromDate"].ToString()).ToString("dd/MM/yyyy");
        //        //    GrdShift.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["ToDate"].ToString()).ToString("dd/MM/yyyy");
        //        //    GrdShift.Rows[i].Cells[3].Value = dt.Rows[i]["ShiftName"].ToString();
        //        //    GrdShift.Rows[i].Cells[4].Value = dt.Rows[i]["DepartmentCode"];
        //        //    GrdShift.Rows[i].Cells[5].Value = dt.Rows[i]["DepartmentName"];
        //        //}
        //        //for (int i = 0; i < dt.Rows.Count; i++)
        //        //{
        //        //    GrdRotatShift.Rows.Add();
        //        //    GrdRotatShift[i + 1, 1] = dt.Rows[i]["RotationalShiftCode"].ToString();
        //        //    GrdRotatShift[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["FromDate"].ToString()).ToString("dd/MM/yyyy");
        //        //    GrdRotatShift[i + 1, 3] = Convert.ToDateTime(dt.Rows[i]["ToDate"].ToString()).ToString("dd/MM/yyyy");
        //        //    GrdRotatShift[i + 1, 4] = dt.Rows[i]["ShiftName"].ToString();
        //        //    GrdRotatShift[i + 1, 5] = dt.Rows[i]["DepartmentCode"].ToString();
        //        //    GrdRotatShift[i + 1, 6] = dt.Rows[i]["DepartmentName"].ToString();
        //        //}
        //        //GrdRotatShift.DataSource = dt;

        //        GrdRotatShift.DataSource = dt;
        //        SW.SWRowHeaderNocomp(GrdRotatShift);


        //    }
        //    else 
        //    {
        //        GrdRotatShift.Rows.Count = 1;
        //    }
        //}
        private void FillGrid(string Type)
        {
            DataTable dt = new DataTable();

            switch (Type)
            {
                case "CurrentMonth":
                    dt = BL.SelectRotationalShift("", "CurrentMonth", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, "");
                    break;

                case "All":
                    dt = BL.SelectRotationalShift("", "All", DtAllocatetmp, "", "", "");
                    break;

                case "Get":
                    dt = BL.SelectRotationalShift(TxtShiftId.Text, "Get", DtAllocatetmp, "", "", TxtDeptId.Text);
                    break;

                default:
                    dt = BL.SelectRotationalShift("", "Fill", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, "");
                    break;
            }

            // 🔹 Always bind — even if empty
            GrdRotatShift.DataSource = dt;
            SW.SWRowHeaderNocomp(GrdRotatShift);

            // 🔹 If no data, clear rows but keep headers
            if (dt.Rows.Count == 0)
            {
                GrdRotatShift.Rows.Count = 1; // keep header row only
            }
        }


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Shift":
                    SW.SWComSearch("SELECT distinct ShiftCode,ShiftName, substring(CONVERT (VARCHAR,StartTime, 108),0,6) as StartTime  ,substring(CONVERT (VARCHAR,EndTime, 108),0,6) as EndTime,substring(CONVERT (VARCHAR,TotalWorkingTime, 108),0,6) as TotalWorkingTime from Tbl_Shift", "Shift", "ShiftCode", "ShiftName", this, "", "Shift Code", "Shift Name", "Asc", "substring(CONVERT (VARCHAR,StartTime, 108),0,6)", "StartTime", "substring(CONVERT (VARCHAR,EndTime, 108),0,6)", "EndTime", "substring(CONVERT (VARCHAR,TotalWorkingTime, 108),0,6)", "TotalWorkingTime", "", "", "", "", "", 0, "");
                    break;
                case "EntryNo":
                    SW.SWComSearch("SELECT distinct RotationalShiftCode,FromDate,ToDate,b.ShiftName from Tbl_RotationalShifthd a,Tbl_Shift b where  a.ShiftCode=b.ShiftCode and a.Accyear='" + MdlAuto.StrAccYear + "' ", "EntryNo", "RotationalShiftCode", "FromDate", this, "where", "Entry No", "From Date", "Asc", "ToDate", "To Date", "b.ShiftName", "Shift Name", "", "", "", "", "", "", "", 0, "");
                    break;

                case "RotShit":
                    SW.SWComSearch("Select distinct a.ShiftCode,b.ShiftName from Tbl_RotationalShifthd a inner join Tbl_Shift b on a.ShiftCode=b.ShiftCode and a.Accyear='" + MdlAuto.StrAccYear + "' ", "RotShit", "a.ShiftCode", "b.ShiftName", this, "where", "Shift Code", "Shift Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Department":
                    SW.SWComSearch("Select distinct a.DepartmentName,a.DepartmentCode from Tbl_DepartmentMaster a,tbl_employeemaster b where a.DepartmentCode=b.DepartmentCode", "Department", "a.DepartmentName", "a.DepartmentCode", this, "where", "Department Name", "Department Code", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "RotDepat":
                    SW.SWComSearch("Select distinct a.DepartmentCode,b.DepartmentName from Tbl_RotationalShifthd a inner join tbl_departmentmaster b on  a.DepartmentCode=b.DepartmentCode and a.Accyear='" + MdlAuto.StrAccYear + "' ", "RotDepat", "a.DepartmentCode", "b.DepartmentName", this, "where", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Department":
                    TxtDepartmentCode.Text = FrmView.ListSubVar;
                    TxtDepartmentName.Text = FrmView.listvar;
                    FlxGrdRotatioansft.Rows.Count = 1;
                    break;

                case "Shift":
                    Txtshift.Text = FrmView.listvar;
                    TxtshiftName.Text = FrmView.ListSubVar;
                    Txtstarttime.Text = FrmView.ListSubVar1;
                    txtEndTime.Text = FrmView.ListSubVar2;
                    TxttotalWork.Text = FrmView.ListSubVar3;
                    break;
                case "EntryNo":
                    TxtSShiftCode.Text = FrmView.listvar;
                    break;

                case "RotShit":
                    TxtShiftId.Text = FrmView.listvar;
                    TextShiftName.Text = FrmView.ListSubVar;
                    FlxGrdRotatioansft.Rows.Count = 1;
                    break;

                case "RotDepat":
                    TxtDeptId.Text = FrmView.listvar;
                    TxtDeptName.Text = FrmView.ListSubVar;
                    FlxGrdRotatioansft.Rows.Count = 1;
                    break;
            }
        }


        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Rotational Shift Allocation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtShiftCode.Focus();
                    FlxGrdRotatioansft.Rows.Count = 1;
                    CodeGen();
                    checkListEmployeeType.Enabled = true;
                    ChkCat.Enabled = true;
                    TxtFromDate.Enabled = true;
                    TxtToDate.Enabled = true;
                    DTP1.Enabled = true;
                    DTP2.Enabled = true;
                    TxtshiftName.Enabled = true;
                    TxtDepartmentName.Enabled = true;
                    ChkCat.Checked = true;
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
                TxtSShiftCode.Clear();
                FillGrid("All");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmShift_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "UOM", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "UOM", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtTotTime_TextChanged(object sender, EventArgs e)
        {
            // TxtTotTime.Text = (TxtStartTime.Text + TxtEndTime.Text).ToString();
        }

        private void FrmShift_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdShift);
                SW.SWRowHeaderNo(GrdShift);
                SW.SetFunctionalrights("HR", "Rotational Shift Allocation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                //  DtSelect = BL.SelectRotationalShift("", "ShiftAutoComplete");
                //  SW.SWSetAutoCompleteTextBox(TxtShiftName, DtSelect);
                //*****//
                TxtShiftCode.Focus();
                CodeGen();
                CmbMainGroup();
                ChkCat.Checked = true;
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
            IncNo = SW.SWGetMaxCode("Tbl_RotationalShiftHD", "IncNo", "AccYear", "", MdlAuto.StrAccYear, "");
            TxtShiftCode.Text = Convert.ToString(String.Format("{0:D4}", IncNo)) + "/" + MdlAuto.StrAccYear;
        }

        private void FrmShift_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Rotational Shift Allocation");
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

        private void FrmShift_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdShift_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdShift.CurrentRow.Cells[0].Value) != "")
                {
                    FrmShift_Activated("", e);

                    if (GrdShift.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("HR", "Rotational Shift Allocation");
                        StrAction = "Update";

                        DisplayHeaderTable(Convert.ToString(GrdShift.CurrentRow.Cells[0].Value), "Select");
                        DisplayDtTable(Convert.ToString(GrdShift.CurrentRow.Cells[0].Value), "SelectDt");
                        tabControl1.SelectedTab = TpAdd;
                        //checkListEmployeeType.Enabled = false;
                        //  ChkCat.Enabled = false;
                        TxtFromDate.Enabled = false;
                        TxtToDate.Enabled = false;
                        DTP1.Enabled = false;
                        DTP2.Enabled = false;
                        TxtshiftName.Enabled = false;
                        TxtDepartmentName.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                        DataTable DateList = new DataTable();
                        DateList = BL.SelectRotationalShift("", "CheckDateReverse", DtAllocatetmp, Convert.ToString(GrdShift.CurrentRow.Cells[1].Value), Convert.ToString(GrdShift.CurrentRow.Cells[2].Value), TxtDepartmentCode.Text);
                        if (Convert.ToUInt32(DateList.Rows[0]["AttendanceDate"]) > 0)
                        {
                            BtnSubmit.Enabled = false;
                            MessageBox.Show("Rotational shift moved to Attendance.Edit not allowed", CompanyName);
                        }

                        TxtToDate.Focus();
                    }

                    else if (GrdShift.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("HR", "Rotational Shift Allocation");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        //if (SW.ChkReverseData("This ShiftCode", "Tbl_EmployeeMaster", "ShiftCode", Convert.ToString(GrdShift.CurrentRow.Cells[0].Value), "", "", "Employee Master"))
                        //{
                        DataTable DateList = new DataTable();
                        DateList = BL.SelectRotationalShift("", "CheckDateReverse", DtAllocatetmp, Convert.ToString(GrdShift.CurrentRow.Cells[1].Value), Convert.ToString(GrdShift.CurrentRow.Cells[2].Value), TxtDepartmentCode.Text);
                        if (Convert.ToUInt32(DateList.Rows[0]["AttendanceDate"]) == 0)
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectRotationalShift(Convert.ToString(GrdShift.CurrentRow.Cells[0].Value), "Delete", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, "");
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
                                FillGrid("CurrentMonth");
                                checkListEmployeeType.Enabled = true;
                                ChkCat.Enabled = true;
                                // }
                            }
                        }
                        else
                        {
                            MessageBox.Show("Rotational shift moved to Attendance.Delete not allowed", CompanyName);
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

        private void GrdShift_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdShift);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdShift_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdShift);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShiftCode_KeyDown(object sender, KeyEventArgs e)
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


        private void TxtShiftCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtShiftCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_Shift", "ShiftCode", TxtShiftCode.Text) == false)
                        {
                            TxtShiftCode.Text = "";
                            TxtShiftCode.Focus();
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

        private void TxtShiftName_Validated(object sender, EventArgs e)
        {
            if (TxtToDate.Text != "" && TxtFromDate.Text != "")
            {
                if (TxtFromDate.Text.Length < 10)
                {
                    SW.IsDate(TxtFromDate.Text);
                    TxtFromDate.Clear();
                    TxtFromDate.Focus();
                }

                if (TxtToDate.Text.Length < 10)
                {
                    SW.IsDate(TxtToDate.Text);
                    TxtToDate.Clear();
                    TxtToDate.Focus();
                }
                else
                {

                    //DataTable dt = new DataTable();
                    //dt = BL.SelectRotationalShift(TxtToDate.Text, "CheckDate", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);
                    //if (dt.Rows.Count > 0)
                    //{
                    //    MessageBox.Show("Already Processed this Date", SW.strCompanyName);
                    //    TxtToDate.Clear();
                    //    return;
                    //}

                    //if (dt.Rows[0]["ProcessDate"] == "0" && dt.Rows[0]["ProcessDate"] == null && dt.Rows[0]["ProcessDate"] == "")
                    //{
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Already Processed this Date",SW.strCompanyName);
                    //    return;
                    //}

                    //if (SW.ChkRepeatData("Tbl_RotationalShiftHd", "ProcessDate", Convert.ToDateTime(TxtEntryDate.Text).ToString("dd/MM/yyyy")) == false)
                    //{
                    //    TxtEntryDate.Text = "";
                    //    TxtEntryDate.Focus();
                    //}

                }
            }
        }

        private void TxtSShiftCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtSShiftCode_Enter(object sender, EventArgs e)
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

        private void TxtSShiftCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtSShiftCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtSShiftCode_Leave(object sender, EventArgs e)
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

        private void TxtSShiftCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSShiftCode.Text != "")
                { 
                    GrdShift.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectRotationalShift(FrmView.listvar, "TextChanged", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdShift.Rows.Add();
                            GrdShift.Rows[i].Cells[0].Value = dt.Rows[i]["RotationalShiftCode"].ToString();
                            GrdShift.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["FromDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdShift.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["ToDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdShift.Rows[i].Cells[3].Value = dt.Rows[i]["ShiftName"].ToString();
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

        private void TxtStartTime_KeyPress(object sender, KeyPressEventArgs e)
        {


        }

        private void TxtEndTime_KeyPress(object sender, KeyPressEventArgs e)
        {
        }


        private void TxtTotTime_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtsLunchTotaltime.Text != "")
            //    {
            //        if (TxtTotTime.Text != "")
            //        {
            //            if (TxtTotTime.Text.Length == 5)
            //            {
            //                DateTime DT6 = Convert.ToDateTime(TxtsLunchTotaltime.Text);
            //                DateTime DT5 = Convert.ToDateTime(TxtTotTime.Text);
            //                TimeSpan TS = DT5 - DT6;
            //                TxtTotalWorkingTime.Text = TS.ToString().Substring(0, 5);
            //            }
            //            else
            //            {
            //                TxtTotalWorkingTime.Clear();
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



        private void TxtShiftCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }










        private void TxtLunchStTime_TextChanged(object sender, EventArgs e)
        {

        }



        private void checkedListBox_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void GrpAdd_Enter(object sender, EventArgs e)
        {

        }

        private void ChkCat_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCat.Checked == true)
            {
                for (int i = 0; i < checkListEmployeeType.Items.Count; i++)
                {
                    checkListEmployeeType.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < checkListEmployeeType.Items.Count; i++)
                {
                    checkListEmployeeType.SetItemChecked(i, false);
                }
            }
        }
        private void CmbMainGroup()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectRotationalShift("", "EmployeeCate", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, "");
            if (dt.Rows.Count > 0)
            {
                checkListEmployeeType.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    checkListEmployeeType.Items.Add(dt.Rows[i]["EmployeeCategory"].ToString());
                }
                //ChkListCat.SelectedIndex = 0;
            }
        }

        private void Btnprocess_Click(object sender, EventArgs e)
        {
            //   int MonthNo = CmbMonth.SelectedIndex + 1;
            // string Year = Convert.ToString(TxtYear.Text);
            if (TxtToDate.Text != "" && TxtFromDate.Text != "")
            {
                if (TxtshiftName.Text == "")
                {
                    MessageBox.Show("Shift Name should not be empty", SW.strCompanyName);
                    return;
                }


                DataTable Checkrepeat = new DataTable();
                if (BtnSubmit.Text == "&Submit")
                {
                    Checkrepeat = BL.SelectRotationalShift(Txtshift.Text, "CheckDate", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, TxtDepartmentCode.Text);
                    if (Checkrepeat.Rows.Count > 0)
                    {
                        int RepeatData = 0;
                        RepeatData = Convert.ToInt16(Checkrepeat.Rows[0]["CheckRepeat"]);
                        if (RepeatData > 0)
                        {
                            MessageBox.Show("This From and To Date already processed", SW.strCompanyName);
                            return;
                        }
                    }
                }

                DtDatas = new DataTable();
                DRows = null;
                DtAllocate = new DataTable();
                DtDatas.Columns.Add(new DataColumn("EmployeeCategory", typeof(String)));

                for (int i = 0; i < checkListEmployeeType.Items.Count; i++)
                {
                    if (checkListEmployeeType.GetItemChecked(i))
                    {
                        string str = (string)checkListEmployeeType.Items[i];
                        //   string str1 = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", str);
                        DRows = DtDatas.NewRow();
                        DRows["EmployeeCategory"] = str;
                        DtDatas.Rows.Add(DRows);
                        DtAllocate = DtDatas;
                    }
                    else
                    {
                        string str = (string)checkListEmployeeType.Items[i];
                    }
                }
                DataTable DtDataSelect = new DataTable();

                DtDataSelect = BL.SelectRotationalShift(TxtShiftCode.Text, "Process", DtAllocate, TxtFromDate.Text, TxtToDate.Text, TxtDepartmentCode.Text);

                FlxGrdRotatioansft.Rows.Count = 1;
                if (DtDataSelect.Rows.Count > 0)
                {
                    for (int i = 0; i < DtDataSelect.Rows.Count; i++)
                    {
                        FlxGrdRotatioansft.Rows.Add();
                        FlxGrdRotatioansft[i + 1, "EmployeeCode"] = DtDataSelect.Rows[i]["EmployeeCode"].ToString();
                        FlxGrdRotatioansft[i + 1, "EmployeeName"] = DtDataSelect.Rows[i]["EmployeeName"].ToString();
                        FlxGrdRotatioansft[i + 1, "SwapCardNo"] = DtDataSelect.Rows[i]["SwapCardNo"].ToString();
                        FlxGrdRotatioansft[i + 1, "PSelect"] = DtDataSelect.Rows[i]["PSelect"];
                    }
                    SW.SWRowHeaderNocomp(FlxGrdRotatioansft);
                }
                else
                {
                    MessageBox.Show("No Data Available", SW.strCompanyName);
                    return;
                }
            }

            else
            {
                MessageBox.Show("Please enter the From Date and To Date", SW.strCompanyName);
                return;
            }


        }

        private void TxtshiftName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Shift");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtshiftName_Leave(object sender, EventArgs e)
        {
            LblHp2.Visible = false;
        }

        private void TxtshiftName_Enter(object sender, EventArgs e)
        {
            LblHp2.Visible = true;
        }

        private void TxtshiftName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Shift");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtshiftName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Shift");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtEntryDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtToDate);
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtToDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            //if (StrAction == "Save")
            //{
            //    DataTable dt = new DataTable();
            //    dt = BL.SelectRotationalShift(TxtToDate.Text, "CheckDate", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);
            //    if (dt.Rows.Count > 0)
            //    {
            //        MessageBox.Show("Already Processed this Date", SW.strCompanyName);
            //        TxtToDate.Clear();
            //        return;
            //    }
            //}
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            //if (StrAction == "Save")
            //{
            //    DataTable dt = new DataTable();
            //    dt = BL.SelectRotationalShift(TxtToDate.Text, "CheckDate", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);
            //    if (dt.Rows.Count > 0)
            //    {
            //        MessageBox.Show("Already Processed this Date", SW.strCompanyName);
            //        TxtToDate.Clear();
            //        return;
            //    }
            //}
        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFromDate);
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

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtDepartmentName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Department");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
            FrmV.ShowDialog(this);
        }

        private void TxtDepartmentName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtDepartmentName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Department");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {
                FillGrid("CurrentMonth");
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            FillGrid("CurrentMonth");
            TxtShiftId.Clear();
            TextShiftName.Clear();
            TxtDeptId.Clear();
            TxtDeptName.Clear();
        }

        private void GrpShift_Enter(object sender, EventArgs e)
        {

        }

        private void label12_Click(object sender, EventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void TxtFromDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void TpAdd_Click(object sender, EventArgs e)
        {

        }

        private void FlxGrdRotatioansft_Click(object sender, EventArgs e)
        {

        }

        private void GrdRotatShift_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = GrdRotatShift.Row;

            if (GrdRotatShift.MouseRow > 0)
            {
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(GrdRotatShift[CurrentRow, 1]) != "")
                    {
                        if (GrdRotatShift.ColSel == 7)
                        {
                            StrAction = "Update";

                            DisplayHeaderTable(Convert.ToString(GrdRotatShift[CurrentRow, 1]), "Select");
                            DisplayDtTable(Convert.ToString(GrdRotatShift[CurrentRow, 1]), "SelectDt");
                            tabControl1.SelectedTab = TpAdd;
                            //checkListEmployeeType.Enabled = false;
                            //  ChkCat.Enabled = false;
                            TxtFromDate.Enabled = false;
                            TxtToDate.Enabled = false;
                            DTP1.Enabled = false;
                            DTP2.Enabled = false;
                            TxtshiftName.Enabled = false;
                            TxtDepartmentName.Enabled = false;
                            SW.SWFormButtonStatus(this, "Update");
                            DataTable DateList = new DataTable();
                            DateList = BL.SelectRotationalShift("", "CheckDateReverse", DtAllocatetmp, Convert.ToString(GrdRotatShift[CurrentRow, 2]), Convert.ToString(GrdRotatShift[CurrentRow, 3]), TxtDepartmentCode.Text);
                            if (Convert.ToUInt32(DateList.Rows[0]["AttendanceDate"]) > 0)
                            {
                                BtnSubmit.Enabled = false;
                                MessageBox.Show("Rotational shift moved to Attendance.Edit not allowed", CompanyName);
                            }

                            TxtToDate.Focus();
                        }
                        else if (GrdRotatShift.ColSel == 8)
                        {
                            SW.SetFunctionalrights("HR", "Rotational Shift Allocation");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            //if (SW.ChkReverseData("This ShiftCode", "Tbl_EmployeeMaster", "ShiftCode", Convert.ToString(GrdShift.CurrentRow.Cells[0].Value), "", "", "Employee Master"))
                            //{
                            DataTable DateList = new DataTable();
                            DateList = BL.SelectRotationalShift("", "CheckDateReverse", DtAllocatetmp, Convert.ToString(GrdRotatShift[CurrentRow, 2]), Convert.ToString(GrdRotatShift[CurrentRow, 3]), TxtDepartmentCode.Text);
                            if (Convert.ToUInt32(DateList.Rows[0]["AttendanceDate"]) == 0)
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectRotationalShift(Convert.ToString(GrdRotatShift[CurrentRow, 1]), "Delete", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, "");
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
                                    FillGrid("CurrentMonth");
                                    checkListEmployeeType.Enabled = true;
                                    ChkCat.Enabled = true;
                                    // }
                                }
                            }
                            else
                            {
                                MessageBox.Show("Rotational shift moved to Attendance.Delete not allowed", CompanyName);
                            }
                        }

                    }
                }

            }
        }

        private void TxtShiftId_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RotShit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtDeptId_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("RotDepat");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSShiftCode.Clear();
                FillGrid("Get");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShiftId_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RotShit");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtShiftId_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RotShit");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtDeptId_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RotDepat");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

        private void TxtDeptId_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RotDepat");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RotationalShift");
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

      
       
    }
}
