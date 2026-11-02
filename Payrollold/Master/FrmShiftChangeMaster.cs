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
    public partial class FrmShiftChangeMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable DtAllocatetmp = new DataTable();
        int IncNo;

        public FrmShiftChangeMaster()
        {
            InitializeComponent();
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Shift":
                    SW.SWComSearch("SELECT distinct ShiftCode,ShiftName, substring(CONVERT (VARCHAR,StartTime, 108),0,6) as StartTime  ,substring(CONVERT (VARCHAR,EndTime, 108),0,6) as EndTime,substring(CONVERT (VARCHAR,TotalWorkingTime, 108),0,6) as TotalWorkingTime from Tbl_Shift", "Shift", "ShiftCode", "ShiftName", this, "", "Shift Code", "Shift Name", "Asc", "substring(CONVERT (VARCHAR,StartTime, 108),0,6)", "StartTime", "substring(CONVERT (VARCHAR,EndTime, 108),0,6)", "EndTime", "substring(CONVERT (VARCHAR,TotalWorkingTime, 108),0,6)", "TotalWorkingTime", "", "", "", "", "", 0, "");
                    break;
                case "EntryNo":
                    SW.SWComSearch("SELECT distinct RotationalShiftCode,FromDate,ToDate,b.ShiftName from Tbl_ShiftChangeMaster a,Tbl_Shift b where  a.ShiftCode=b.ShiftCode and a.Accyear='" + MdlAuto.StrAccYear + "' ", "EntryNo", "RotationalShiftCode", "FromDate", this, "where", "Entry No", "From Date", "Asc", "ToDate", "To Date", "b.ShiftName", "Shift Name", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Department":
                    SW.SWComSearch("Select distinct a.DepartmentName,a.DepartmentCode from Tbl_DepartmentMaster a,tbl_employeemaster b where a.DepartmentCode=b.DepartmentCode", "Department", "a.DepartmentName", "a.DepartmentCode", this, "where", "Department Name", "Department Code", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "GridEmployee":
                    SW.SWComSearch("select distinct a.EmployeeCode,b.EmployeeName from Tbl_RotationalShiftHD a,tbl_employeemaster b where a.EmployeeCode=b.EmployeeCode and ProcessDate between convert(date,'" + TxtFromDate.Text + "',103) and convert(date,'" + TxtToDate.Text + "',103)", "GridEmployee", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }
        public void DisplayHeaderTable(String ShiftCode, String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectShiftChangeMaster(ShiftCode, "Select", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);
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
                 //TxtEmplyeeCode.Text = Convert.ToString(GrdShift.CurrentRow.Cells[4].Value);
                //TxtEmployeeName.Text = Convert.ToString(GrdShift.CurrentRow.Cells[5].Value);
            }
            //dt = BL.SelectRotationalShift(ShiftCode, "UpdateCategory", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text, TxtDepartmentCode.Text);
            //if (dt.Rows.Count > 0)
            //{
            //    bool chk = false;
            //    for (int i = 0; i < checkListEmployeeType.Items.Count; i++)
            //    {
            //        chk = dt.AsEnumerable().Where(d => d.Field<string>("EmployeeCategory").Equals(Convert.ToString(checkListEmployeeType.Items[i]))).Count() > 0;
            //        if (chk)
            //        {
            //            checkListEmployeeType.SetItemChecked(i, true);
            //        }
            //    }
            //}
        }

        public void DisplayDtTable(String ShiftCode, String Type)
        {
            DataTable dt = new DataTable();
            FlxGrdRotatioansft.Rows.Count = 1;
            dt = BL.SelectShiftChangeMaster(ShiftCode, "SelectDt", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);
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
        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {
                FillGrid("CurrentMonth");
            }
        }


        private void FillGrid(string Type)
        {
            GrdShift.Rows.Clear();
            DataTable dt = new DataTable();
            if (Type == "CurrentMonth")
            {
                dt = BL.SelectShiftChangeMaster("", "CurrentMonth", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);
            }
            else
            {
                dt = BL.SelectShiftChangeMaster("", "Fill", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);
            }
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdShift.Rows.Add();
                    GrdShift.Rows[i].Cells[0].Value = dt.Rows[i]["RotationalShiftCode"].ToString();
                    GrdShift.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["FromDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdShift.Rows[i].Cells[2].Value = Convert.ToDateTime(dt.Rows[i]["ToDate"].ToString()).ToString("dd/MM/yyyy");
                    GrdShift.Rows[i].Cells[3].Value = dt.Rows[i]["ShiftName"].ToString();
                    GrdShift.Rows[i].Cells[4].Value = dt.Rows[i]["EmployeeCode"];
                   // GrdShift.Rows[i].Cells[5].Value = dt.Rows[i]["EmployeeName"];
                }
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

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
                case "GridEmployee":
                    int RowCount = FlxGrdRotatioansft.Row;
                    if (SW.SWFlexGridCheckReapted(FlxGrdRotatioansft, FrmView.listvar, 1))
                    {
                        FlxGrdRotatioansft.Rows[RowCount][1] = FrmView.listvar;
                        FlxGrdRotatioansft.Rows[RowCount][2] = FrmView.ListSubVar;
                        FlxGrdRotatioansft.Rows[RowCount][3] = "Click"; 
                        FlxGrdRotatioansft.Select(RowCount, 3);
                    }
                    else
                    {
                        MessageBox.Show("Employee Code Already Exists", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNoComp(FlxGrdRotatioansft);
                    break;

            }
        }

        private void Btnprocess_Click(object sender, EventArgs e)
        {
            if (TxtToDate.Text != "" && TxtFromDate.Text != "")
            {
                if (TxtshiftName.Text == "")
                {
                    MessageBox.Show("Shift Name should not be empty", SW.strCompanyName);
                    return;
                }


            }
        }

        private void TxtshiftName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Shift");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShiftChangeMaster");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShiftChangeMaster");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShiftChangeMaster");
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
        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_ShiftChangeMaster", "IncNo", "AccYear", "", MdlAuto.StrAccYear, "");
            TxtShiftCode.Text = Convert.ToString(String.Format("{0:D4}", IncNo)) + "/" + MdlAuto.StrAccYear;
        }

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtFromDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void TxtFromDate_Validated(object sender, EventArgs e)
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
            }
        }

        private void TxtToDate_Validated(object sender, EventArgs e)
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
            }
        }

        private void FrmShiftChangeMaster_Load(object sender, EventArgs e)
        {
            FlxGrdRotatioansft.Rows.Count = 2;
            CodeGen();
        }

        private void FlxGrdRotationsft_Click(object sender, EventArgs e)
        {
            if (FlxGrdRotatioansft.MouseRow > 0)
            {
                if (FlxGrdRotatioansft.Col == 3)
                {
                    if (Convert.ToString(FlxGrdRotatioansft[FlxGrdRotatioansft.Row, 1]) != "")
                    {
                        DataTable dt = new DataTable();
                        dt = BL.SelectShiftChangeMaster(Convert.ToString(FlxGrdRotatioansft[FlxGrdRotatioansft.Row, 1]), "OldShiftdetails", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);
                        PopUp pop = new PopUp();
                        pop.Data(dt, this, "Shift Change Master",null);
                        pop.ShowDialog();
                    }
                }
            }
        }

        private void FlxGrdRotationsft_DoubleClick(object sender, EventArgs e)
        {
            if (FlxGrdRotatioansft.MouseCol >= 1 && FlxGrdRotatioansft.MouseRow >= 1)
            {
                if (FlxGrdRotatioansft.Col == 1)
                {
                    if (TxtFromDate.Text != "" && TxtToDate.Text != "")
                    {
                        Callsearch("GridEmployee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShiftChangeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("From and to date should not be empty");
                    }
                }
            }

        }

        private void FlxGrdRotationsft_Enter(object sender, EventArgs e)
        {
            FlxGrdRotatioansft.Select(1, 1);

        }

        private void FlxGrdRoatationsft_KeyDown(object sender, KeyEventArgs e)
        {
            //if (FlxGrdRotatioansft.ColSel == 1)
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("GridEmployee");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShiftChangeMaster");
            //        FrmV.ShowDialog(this);
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //    }
            //}

            if (FlxGrdRotatioansft.ColSel == 1)
            {
                if (TxtFromDate.Text != "" && TxtToDate.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GridEmployee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShiftChangeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("From and to date should not be empty");
                }
            }

            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdRotatioansft.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdRotatioansft);
                    SW.SWRowHeaderNocomp(FlxGrdRotatioansft);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdRotatioansft);
                SW.SWRowHeaderNocomp(FlxGrdRotatioansft);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdRotatioansft, FlxGrdRotatioansft.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxGrdRotatioansft);
            }

        }

        private void FlxGrdRotationsft_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlxGrdRotatioansft.ColSel == 1)
            {
                if (TxtFromDate.Text != "" && TxtToDate.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("GridEmployee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShiftChangeMaster");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("From and to date should not be empty");
                }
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
        private void Insert(String Type)
        {
            DataTable dt = new DataTable();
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
            DateList = BL.SelectShiftChangeMaster("", "CheckDate1", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);

            for (int j = 0; j < DateList.Rows.Count; j++)
            {
                for (int i = 0; i < FlxGrdRotatioansft.Rows.Count - 1; i++)
                {
                   
                        DRow = DtData.NewRow();
                        DRow["EmployeeCode"] = Convert.ToString(FlxGrdRotatioansft[i + 1, 1]);
                        DRow["ProcessDate"] = Convert.ToDateTime(DateList.Rows[j]["Date"]).ToString("dd/MM/yyyy");
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                
                }
            }
            dt = BL.insertShiftChangeMaster(TxtShiftCode.Text, TxtToDate.Text, Txtshift.Text, SWOT_MFG.MdlAuto.StrUserName,
               (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtShiftCode.Text, Type, DtAllocate, TxtFromDate.Text);

             StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Shift Change Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtShiftCode.Focus();
                //checkListEmployeeType.Enabled = true;
                //ChkCat.Enabled = true;
                FlxGrdRotatioansft.Rows.Count = 1;
                FlxGrdRotatioansft.Rows.Count = 2;
                TxtFromDate.Enabled = true;
                TxtToDate.Enabled = true;
                DTP1.Enabled = true;
                DTP2.Enabled = true;
                TxtshiftName.Enabled = true;
                //TxtEmployeeCode.Enabled = true;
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

                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlxGrdRotatioansft))
                    {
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Shift Change Master");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtShiftCode.Focus();
                    FlxGrdRotatioansft.Rows.Count = 1;
                    FlxGrdRotatioansft.Rows.Count = 2;
                    CodeGen();
                    TxtFromDate.Enabled = true;
                    TxtToDate.Enabled = true;
                    DTP1.Enabled = true;
                    DTP2.Enabled = true;
                    TxtshiftName.Enabled = true;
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

        private void TxtSShiftCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShiftChangeMaster");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShiftChangeMaster");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShiftChangeMaster");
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

        private void  TxtSShiftCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSShiftCode.Text != "")
                {
                    GrdShift.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectShiftChangeMaster(FrmView.listvar, "TextChanged", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);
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

        private void GrdShift_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdShift.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdShift.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("HR", "Shift Change Master");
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
                        //TxtDepartmentName.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                        TxtToDate.Focus();
                    }
                    else if (GrdShift.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("HR", "Shift Change Master");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        //if (SW.ChkReverseData("This ShiftCode", "Tbl_EmployeeMaster", "ShiftCode", Convert.ToString(GrdShift.CurrentRow.Cells[0].Value), "", "", "Employee Master"))
                        //{
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectShiftChangeMaster(Convert.ToString(GrdShift.CurrentRow.Cells[0].Value), "Delete", DtAllocatetmp, TxtFromDate.Text, TxtToDate.Text);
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
                            //checkListEmployeeType.Enabled = true;
                            //ChkCat.Enabled = true;
                            // }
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

        private void FrmShift_Activated(object sender, EventArgs e)
        {
           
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
                SW.SetFunctionalrights("HR", "Shift Change Master");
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

        private void FrmShift_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdShift);
                SW.SWRowHeaderNo(GrdShift);
                SW.SetFunctionalrights("HR", "Shift Change Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                //  DtSelect = BL.SelectRotationalShift("", "ShiftAutoComplete");
                //  SW.SWSetAutoCompleteTextBox(TxtShiftName, DtSelect);
                //*****//
                TxtShiftCode.Focus();
                CodeGen();
                //CmbMainGroup();
                //ChkCat.Checked = true;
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

        private void button1_Click(object sender, EventArgs e)
        {
            FillGrid("CurrentMonth");
        }

    }
}
