using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmEmployeeAssigning : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        DataTable dt1 = new DataTable();
        int _intIncNo;
        String StrAction, ErrorResult;
        public static string SelEntNo = "";
        private int TotalPage = 0;
        //private const int WM_NCLBUTTONDBLCLK = 0xA3;
        //const int WM_SYSCOMMAND = 0x0112;
        //const int SC_MOVE = 0xF010;

        //protected override void WndProc(ref Message m)
        //{

        //    if (m.Msg == WM_NCLBUTTONDBLCLK)
        //    {
        //        m.Result = IntPtr.Zero;
        //        return;
        //    }
        //    else if (m.Msg == WM_SYSCOMMAND)
        //    {
        //        int command = m.WParam.ToInt32() & 0xfff0;
        //        if (command == SC_MOVE)
        //            return;
        //    }
        //    base.WndProc(ref m);
        //}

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
        public FrmEmployeeAssigning()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmEmployeeAssigning_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Maintenance", "Employee Assigning");

                CodeGen();
                radioButton1.Checked = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

        }
        public void Combobox()
        {
            //DataTable dt45 = new DataTable();
            //dt45 = BL.EmpAssignSelect("CategoryName", TxtLocCode.Text, TxtInspect.Text, "", "","");
            //if (dt45.Rows.Count > 0)
            //{
            //    cmbtype.Items.Clear();
            //    for (int i = 0; i < dt45.Rows.Count; i++)
            //    {
            //        cmbtype.Items.Add(dt45.Rows[i]["MainName"].ToString());
            //    }
            //    //CmbMatType.Enabled = true;

            //}

        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //String Username = MdlAuto.StrLoginEmployeeCode;
                //DataTable dt = new DataTable();
                //dt = BL.EmpAssignSelect("EmpDetail", Username);
                //if (dt.Rows.Count > 0)
                //{

                //    TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                //    TxtLocName.Text = dt.Rows[0]["LocationName"].ToString();
                //    TxtEmp.Text = dt.Rows[0]["EmployeeName"].ToString();
                //    TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //}

                if (TxtLocCode.Text != "")
                {
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtJobOrdDate.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtJobOrdDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    //}
                    _intIncNo = SW.SWGetMaxCode("Tbl_EmployeeAssigningHt", "IncNo", "", "", "", "");
                    if (_intIncNo == null)
                    {
                        _intIncNo = 0;
                    }
                    else
                    {

                    }
                    TxtTransNo.Text = "EM" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    //TxtEmp.Text = SW.SWGet_Name("EmployeeName", "tbl_employeemaster", "EmployeeCode", MdlAuto.StrUserName);
                    TxtEmp.Text = MdlAuto.StrUserName;
                    TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    txtAccYear.Text = MdlAuto.StrAccYear;


                }
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Emp":
                        SW.SWComSearch("MaintenanceScheduleConfCallsearch", "EmployeeName", "Emp", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Emp1":
                        SW.SWComSearch("MaintenanceScheduleConfCallsearch", "EmployeeName", "Emp1", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Location":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "BDMAINLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                    case "SLocation":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "BDMAINSLOCATION", "SLocation", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                    case "Trans":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "TransNo", "STransNo", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                int rowc = FlxGrdMacMainSch.RowSel;

                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "Emp":
                        FlxGrdMacMainSch[rowc, 7] = FrmViewNew.ListSubVar;
                        FlxGrdMacMainSch[rowc, 9] = FrmViewNew.listvar;
                        break;
                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        CodeGen();
                        Combobox();
                        break;
                    case "Emp1":
                        TxtAssignCode.Text = FrmViewNew.listvar;
                        TxtAssignName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "SLocation":
                        TxtSLocationcode.Text = FrmViewNew.listvar;
                        TxtSLocationName.Text = FrmViewNew.ListSubVar;
                        TxtSLocationcode.ForeColor = Color.Black;
                        break;

                    case "STransNo":
                        TxtSTransNo.Text = FrmViewNew.listvar;
                        TxtSTransNo.ForeColor = Color.Black;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void BtnSubmit_Click_1(object sender, EventArgs e)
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
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    FlxGrdMacMainSch.Rows.Count = 1;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        private void InsertTable(string FlagType)
        
        {
            String s = cmbtype.Text;
            if (StrAction == "Save")
            {
                CodeGen();
            }

            else if (StrAction == "Update")
            {
                //_intIncNo = Convert.ToInt32(TxtTransNo.Text.Substring(9, 11));
            }
            //dt.Rows.Clear();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            string com = TxtTransNo.Text + "/" + txtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("PreparedBy", typeof(string)));
            DtData.Columns.Add(new DataColumn("SchEntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MainName", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("SchType", typeof(string)));
            DtData.Columns.Add(new DataColumn("Date", typeof(string)));
            DtData.Columns.Add(new DataColumn("AssignedTo", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));

            for (int i = 1; i < FlxGrdMacMainSch.Rows.Count; i++)
            {
                string m = Convert.ToString(FlxGrdMacMainSch.Rows[i][9]);
                if (string.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch.Rows[i][7])) == false)
                {
                    DRow = DtData.NewRow();
                    //DRow["JobOrderNo"] = Convert.ToString(com);
                    DRow["LocationCode"] = TxtLocCode.Text;
                    DRow["TransNo"] = Convert.ToString(com);
                    DRow["TransDate"] = TxtTransDate.Text;
                    DRow["PreparedBy"] = TxtEmp.Text;
                    DRow["SchEntryNo"] = Convert.ToString(FlxGrdMacMainSch.Rows[i][1]);
                    DRow["MainName"] = Convert.ToString(FlxGrdMacMainSch.Rows[i][2]);
                    DRow["ItemCode"] = Convert.ToString(FlxGrdMacMainSch.Rows[i][3]);
                    DRow["ItemName"] = Convert.ToString(FlxGrdMacMainSch.Rows[i][4]);
                    DRow["SchType"] = Convert.ToString(FlxGrdMacMainSch.Rows[i][5]);
                    DRow["Date"] = Convert.ToString(FlxGrdMacMainSch.Rows[i][6]);
                    DRow["AssignedTo"] = Convert.ToString(FlxGrdMacMainSch.Rows[i][7]);
                    DRow["EntryNo"] = Convert.ToString(FlxGrdMacMainSch.Rows[i][8]);
                    DRow["EmployeeCode"] = Convert.ToString(FlxGrdMacMainSch.Rows[i][9]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;

                }
            }


            if (DtData.Rows.Count <= 0)
            {
                MessageBox.Show("Atleast Select One Record");
                return;
            }
            int monthDate = 0;
            if (radioButton1.Checked == true)
            {
                monthDate = 1;
            }
            if (radioButton2.Checked == true)
            {
                monthDate = 1;
            }

         


            DataTable dt = new DataTable();
            dt = BL.EmpAssignInsert(TxtLocCode.Text, TxtLocName.Text, txtAccYear.Text, com.ToString(), TxtTransDate.Text, TxtEmp.Text, FlagType, DtAllocate, _intIncNo, cmbtype.Text, cbomonth.Text, txtyear.Text, Convert.ToString(monthDate), TxtInspect.Text);

            ErrorResult = BL.checkErrorinDatatable(dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + Convert.ToString(com) + " " + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Maintenance", "Employee Assigning");
                cmbtype.Items.Clear();
                cmbtype.SelectedIndex = -1;
                //TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
                //TxtPreparedBy.Text = MdlAuto.StrUserName;
                //TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
                //SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
                //GrdSchDt.Rows.Clear();
                //GrdDepartment.Rows.Clear();
                //GrdJobOrder.Rows.Clear();
                //ChkRev.Visible = false;
                //ChkClose.Visible = false;
                //SW.SetFunctionalrights("Production", "Production Schedule");
                //StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                //BtnSubmit.Text = "&Submit";
                //SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                radioButton1.Checked = true;
                //FillGrid();
                //CmbScheduleType.SelectedIndex = -1;
                //FillDepartment();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FlxGrdMacMainSch_Click_1(object sender, EventArgs e)
        {
            try
            {
                if (FlxGrdMacMainSch.Rows.Count > 1)
                {
                    if (FlxGrdMacMainSch.ColSel == 7)
                    {
                        Callsearch("Emp");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
                        FrmV.ShowDialog(this);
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

        private void FlxGrdMacMainSch_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (FlxGrdMacMainSch.Rows.Count > 1)
                {
                    if (FlxGrdMacMainSch.ColSel == 7)
                    {
                        Callsearch("Emp");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
                        FrmV.ShowDialog(this);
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



        private void TxtLocCode_DoubleClick_1(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLocCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void BtnLoad_Click(object sender, EventArgs e)
        {
            for (int i = 0; i < FlxGrdMacMainSch.Rows.Count - 1; i++)
            {

                FlxGrdMacMainSch[i + 1, 7] = TxtAssignName.Text;
                FlxGrdMacMainSch[i + 1, 9] = TxtAssignCode.Text;

            }
        }

        private void TxtAssignCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Emp1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
            FrmV.ShowDialog(this);
        }

        private void TxtAssignCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            Callsearch("Emp1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
            FrmV.ShowDialog(this);
            e.Handled = true;


        }

        private void TxtAssignCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Emp1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
                FrmV.ShowDialog(this);
            }
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

            e.Handled = true;
        }

        private void ChkAssign_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkAssign.Checked == true)
            {
                TxtAssignCode.Visible = true;
                TxtAssignName.Visible = true;
                BtnLoad.Visible = true;
                LblAssign.Visible = true;

            }
            else
            {
                TxtAssignCode.Visible = false;
                TxtAssignName.Visible = false;
                BtnLoad.Visible = false;
                LblAssign.Visible = false;
            }

        }

        private void txtAccYe_TextChanged(object sender, EventArgs e)
        {

        }

        private void cmbtype_Enter(object sender, EventArgs e)
        {
            if (TxtLocCode.Text != "")
            {
                Combobox();
            }
            else
            {
                MessageBox.Show("Please Select the Location", SW.strCompanyName);
            }
        }

        private void TxtTransDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void radioButton1_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton1.Checked == true)
            {
                label2.Visible = true;
                TxtInspect.Visible = true;
                DTP1.Visible = true;
            }
            else
            {
                label2.Visible = false;
                TxtInspect.Visible = false;
                DTP1.Visible = false;
                TxtInspect.Clear();
            }
        }

        private void radioButton2_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton2.Checked == true)
            {
                lblMonth.Visible = true;
                cbomonth.Visible = true;
                txtyear.Visible = true;
                label2.Visible = true;
                label5.Visible = true;
            }
            else
            {
                lblMonth.Visible = false;
                cbomonth.Visible = false;
                txtyear.Visible = false;
                label2.Visible = false;
                label5.Visible = false;
                cbomonth.SelectedIndex = -1;
                txtyear.Clear();
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtInspect.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (cmbtype.Text != "")
            {
                DataTable dt = new DataTable();
                if (TxtLocCode.Text != "")
                {
                    if (cmbtype.Text != "Daily Maintenance")
                    {
                        dt = BL.EmpAssignSelect("FillData", TxtLocCode.Text, cbomonth.Text, cmbtype.Text, txtyear.Text, TxtInspect.Text);
                    }
                    else
                    {
                        dt = BL.EmpAssignSelect("FillDataDailynew", TxtLocCode.Text, cbomonth.Text, cmbtype.Text, txtyear.Text, TxtInspect.Text);
                    }
                }
                else
                {
                    MessageBox.Show("Location Code is Must");
                }
                FlxGrdMacMainSch.Rows.Count = 1;
                FlxGrdMacMainSch.Rows.Fixed = 1;
                FlxGrdMacMainSch.Cols[0].AllowEditing = false;
                FlxGrdMacMainSch.Cols[1].AllowEditing = false;
                FlxGrdMacMainSch.Cols[2].AllowEditing = false;
                FlxGrdMacMainSch.Cols[3].AllowEditing = false;
                FlxGrdMacMainSch.Cols[4].AllowEditing = false;
                FlxGrdMacMainSch.Cols[5].AllowEditing = false;
                FlxGrdMacMainSch.Cols[6].AllowEditing = false;

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlxGrdMacMainSch.Rows.Add();
                        FlxGrdMacMainSch[i + 1, 0] = i + 1;
                        FlxGrdMacMainSch[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                        FlxGrdMacMainSch[i + 1, 2] = dt.Rows[i]["MainName"].ToString();
                        FlxGrdMacMainSch[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                        FlxGrdMacMainSch[i + 1, 4] = dt.Rows[i]["ItemName"].ToString();
                        FlxGrdMacMainSch[i + 1, 5] = dt.Rows[i]["SchType"].ToString();
                        FlxGrdMacMainSch[i + 1, 6] = (Convert.ToDateTime(dt.Rows[i]["Date"]).ToString("dd/MM/yyyy")).ToString();
                        FlxGrdMacMainSch[i + 1, 8] = dt.Rows[i]["EntryNo"].ToString();

                    }
                    FlxGrdMacMainSch.Cols[2].Visible = false;
                }
            }
            else
            {
                MessageBox.Show("Please Select the Type", SW.strCompanyName);
                cmbtype.Focus();
            }
        }

        private void TbCtrlEmployeeAssigning_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlEmployeeAssigning.SelectedTab.Text == "Edit")
                {
                    //   TxtSEntry.Clear();
                    fillgrid();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationcode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtSLocationcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtSLocationcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtSLocationcode_Enter(object sender, EventArgs e)
        {
            if (TxtSLocationcode.Text == "Press F1 For Choose")
            {
                TxtSLocationcode.Text = "";
                TxtSLocationcode.ForeColor = Color.Gray;
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {

            if (TxtSLocationcode.Text == "Press F1 For Choose")
            {
                TxtSLocationcode.Text = "";
                TxtSLocationcode.ForeColor = Color.Gray;
            }
        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Maintenance", "Employee Assigning");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);

                    FlxGrdMacMainSch.Rows.Count = 1;
                    //CodeGen();
                    //FlxGrdMacMainSch.Rows.Count = 2;
                    StrAction = "Save";
                    if (StrAction == "Save")
                    {
                        DTP1.Enabled = true;
                    }
                    else
                    {
                        DTP1.Enabled = false;
                    }
                   // FillGrid("Show");
                    TxtTransNo.Focus();
                    TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //CodeGen();
                    dt1.Rows.Clear();
                    cbomonth.Enabled = true;
                    TxtTransNo.Enabled = true;
                    TxtTransDate.Clear();
                    txtyear.ReadOnly = false;
                    BtnProcess.Enabled = true;
                    TxtLocCode.Focus();
                    //cmbtype.Text = "";
                    cmbtype.SelectedIndex = -1;
                    //cmbtype.Visible = false;
                    lblMonth.Visible = false;
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }


      





        private void TxtSTransNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Trans");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmpAssign");
            FrmV.ShowDialog(this);
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {

            if (TxtSTransNo.Text != "" || TxtSLocationcode.Text != "")
            {
                DataTable dt1 = new DataTable();
                dt1 = BL.EmpAssignSelect("Get", TxtSTransNo.Text, TxtSLocationcode.Text, "", "", "");
                //  SGrdMacBreak.DataSource = dt1;
                GrdMacBreak.Rows.Count = 1;
                if (dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < dt1.Rows.Count; i++)
                    {
                        GrdMacBreak.Rows.Add();
                        GrdMacBreak[i + 1, 0] = dt1.Rows[i]["RowNumber"].ToString();
                        //  MaintenCategory = dt.Rows[i]["MainCode"].ToString();
                        GrdMacBreak[i + 1, 1] = dt1.Rows[i]["TransNo"].ToString();
                        GrdMacBreak[i + 1, 2] = dt1.Rows[i]["ItemCode"].ToString();
                        GrdMacBreak[i + 1, 3] = dt1.Rows[i]["ItemName"].ToString();
                        GrdMacBreak[i + 1, 4] = dt1.Rows[i]["ScheduleType"].ToString();
                        //FlxGrdMacMainSch[i + 1, 5] = dt1.Rows[i]["Pending"].ToString();

                    }
                }

            }
            //else
            //{
            //    MessageBox.Show("TransactionNo is Must");
            //}


        }


        public void fillgrid1()
        {
            DataTable dt1 = new DataTable();
            dt1 = BL.EmpAssignSelect("Fill1", "", "", "", "", "");
            //  SFlxGrdMacChkMap.DataSource = dt1;
            GrdMacBreak.Rows.Count = 1;
            if (dt1.Rows.Count > 0)
            {
                for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    GrdMacBreak.Rows.Add();
                    GrdMacBreak[i + 1, 0] = dt1.Rows[i]["RowNumber"].ToString();
                    //  MaintenCategory = dt.Rows[i]["MainCode"].ToString();
                    GrdMacBreak[i + 1, 1] = dt1.Rows[i]["TransNo"].ToString();
                    GrdMacBreak[i + 1, 2] = dt1.Rows[i]["ItemCode"].ToString();
                    GrdMacBreak[i + 1, 3] = dt1.Rows[i]["ItemName"].ToString();
                    // GrdMacBreak[i + 1, 4] = Convert.ToDateTime(dt1.Rows[i]["TransactionDate"]).ToString("dd/MM/yyyy");
                    GrdMacBreak[i + 1, 4] = dt1.Rows[i]["ScheduleType"].ToString();

                }
            }
        }

        public void DisplayHeaderTable(String flag, String Transno)
        {
            DataTable dt1 = new DataTable();
            dt1 = BL.EmpAssignSelect("SelectHt", Transno, "", "", "", "");
           TxtTransNo.Text = dt1.Rows[0]["TransNo"].ToString().Substring(0,7);
           // TxtTransNo.Text = TxtTransNo.Text.Substring(0, 6);
            TxtTransDate.Text = dt1.Rows[0]["TransDate"].ToString();
            TxtLocCode.Text = dt1.Rows[0]["LocationCode"].ToString();
            TxtLocName.Text = dt1.Rows[0]["LocationName"].ToString();
            TxtInspect.Text = dt1.Rows[0]["InspectDate"].ToString();
            cmbtype.Text = dt1.Rows[0]["CategoryName"].ToString();
            txtAccYear.Text = dt1.Rows[0]["AccYear"].ToString();
            TxtEmp.Text = dt1.Rows[0]["PreparedBy"].ToString();
            //if (dt1.Rows[0]["InspectDate"].ToString() != "" && dt1.Rows[0]["InspectDate"].ToString() != "{}")
            //{


            //    TxtInspect.Text = Convert.ToDateTime(dt1.Rows[0]["InspectDate"]).ToString("dd/MM/yyyy");
            //}
            if (SW.SWGet_Name("ByMonthorDate", "Tbl_EmployeeAssigningHt", "TransNo", TxtSTransNo.Text) == "1")
            {
                radioButton2.Checked = true;
            }
            else
            {
                radioButton2.Checked = false;
            }





        }

        public void fillgrid()
        {
            DataTable dt1 = new DataTable();
            //   dt1 = BL.EmpAssignfill("", "Fill", "", "","");
            dt1 = BL.EmpAssignSelect("Fill", "", "", "", "", "");

            //  SFlxGrdMacChkMap.DataSource = dt1;
            GrdMacBreak.Rows.Count = 1;
            if (dt1.Rows.Count > 0)
            {
                for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    GrdMacBreak.Rows.Add();
                    GrdMacBreak[i + 1, 0] = dt1.Rows[i]["RowNumber"].ToString();
                    //  MaintenCategory = dt.Rows[i]["MainCode"].ToString();
                    // GrdMacBreak[i + 1, 0] = dt1.Rows[i]["RowNumber"].ToString();
                    GrdMacBreak[i + 1, 1] = dt1.Rows[i]["TransNo"].ToString();
                    GrdMacBreak[i + 1, 2] = dt1.Rows[i]["ItemCode"].ToString();
                    GrdMacBreak[i + 1, 3] = dt1.Rows[i]["ItemName"].ToString();
                    GrdMacBreak[i + 1, 4] = dt1.Rows[i]["ScheduleType"].ToString();
                    //   GrdMacBreak[i + 1, 5] =  dt1.Rows[i]["Pending"].ToString();

                }
            }
        }



        public void DisplayDt(String flag, String Transno)
        {
            DataTable dt1 = new DataTable();

            DataTable DT = new DataTable();
            dt1 = BL.EmpAssignSelect("SelectDt", Transno, "", "", "", "");

            FlxGrdMacMainSch.Rows.Count = 1;
            if (dt1.Rows.Count > 0)
            {
                for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    FlxGrdMacMainSch.Rows.Add();
                    FlxGrdMacMainSch[i + 1, 0] = dt1.Rows[i]["RowNumber"].ToString();
                    FlxGrdMacMainSch[i + 1, 1] = dt1.Rows[i]["SchEntryNo"].ToString();
                    FlxGrdMacMainSch[i + 1, 3] = dt1.Rows[i]["ItemCode"].ToString();
                    FlxGrdMacMainSch[i + 1, 4] = dt1.Rows[i]["ItemName"].ToString();
                    FlxGrdMacMainSch[i + 1, 5] = dt1.Rows[i]["ScheduleType"].ToString();
                    FlxGrdMacMainSch[i + 1, 6] = dt1.Rows[i]["Date"].ToString();
                    FlxGrdMacMainSch[i + 1, 7] = dt1.Rows[i]["AssignedTo"].ToString();
                    // FlxGrdMacMainSch[i + 1, 8] = dt1.Rows[i]["Remarks"].ToString();
                    // FlxGrdMacMainSch[i + 1, 9] = dt1.Rows[i]["Empassigndate"].ToString();
                    //if (Convert.ToString(dt1.Rows[i]["CheckData"]) == "1")
                    //{
                    //    GrdMacBreak[i + 1, 7] = true;
                    //}
                    //else
                    //{
                    //    GrdMacBreak[i + 1, 7] = false;
                    //}
                }

                SW.SWRowHeaderNocomp(GrdMacBreak);
            }
        }

        private void GrdMacBreak_MouseClick(object sender, MouseEventArgs e)
        {

            if (GrdMacBreak.MouseRow > 0)
            {
                int selectedRow = GrdMacBreak.Row;
                //string sp = (Convert.ToString(GrdMacBreak[selectedRow, 1]));
                //string[] sps;
                //sps = sp.Split("/".ToCharArray());

                //TxtTransNo.Text = sps[0].Substring(0, 5);
                //txtAccYear.Text = sps[1].ToString();

                if (GrdMacBreak.ColSel == 8)
                {
                    TbCtrlEmployeeAssigning.SelectedTab = Add;
                    SW.SetFunctionalrights("Maintenance", "EmpAssign");
                    StrAction = "Update";
                    SW.SWFormButtonStatus(this, "Update");
                    TxtLocCode.Text = Convert.ToString(GrdMacBreak[selectedRow, 1]);
                    //if (!SW.ChkReverseDataFour("This Item Code", "Tbl_AssignconfHd", "MainCode", MainCode, "MainType", Convert.ToString(CmbMainType.Text), "ItemCode", ItemCode, "DummyNo", DummyNo, "Maintenance Schedule"))
                    //{
                    //    BtnSubmit.Enabled = false;
                    //}

                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    DisplayHeaderTable("SelectHt", Convert.ToString(GrdMacBreak[selectedRow, 1]));
                    DisplayDt("SelectDt", Convert.ToString(GrdMacBreak[selectedRow, 1]));

                    GrdMacBreak.Col = 1;
                    GrdMacBreak.Col = 2;
                }



                else if (GrdMacBreak.ColSel == 9)
                {
                    //if (MdlAuto.StrDelete == "0")
                    //{
                    //    MessageBox.Show("Delete not allowed", CompanyName);
                    //    return;
                    //}


                    SW.SetFunctionalrights("Maintenance", "EmpAssign");
                    GrdMacBreak.Col = 1;
                    //int selectedRow = GrdMacBreak.Row;
                    if (SW.ChkReverseData("This Schedule TransactionNo", "Tbl_AssignconfDt", "TransactionNo", Convert.ToString(GrdMacBreak[selectedRow, 3]), "", "", "Assignment Confirmation"))
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {

                            String DDummyNo = Convert.ToString(GrdMacBreak[selectedRow, 1]);

                            string TempDummyNo = SW.SWGet_Name("TransNo", "Tbl_EmployeeAssigningHt", "TransNo", DDummyNo);
                            if (DDummyNo == TempDummyNo)
                            {
                                SW.SWCntrlsClear(this);
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();

                                DeleteDtData = BL.EmpAssignSelect("Delete", DDummyNo, "", "", "", "");
                                // DeleteDtData = BL.SelectdelAssignCfilonf(Convert.ToString(GrdMacBreak[selectedRow, 2]), "Delete", "", "", Convert.ToString(GrdMacBreak[selectedRow, 3]));
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    GrdMacBreak.Rows.Count = 1;
                                    GrdMacBreak.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");

                                    if (GrdMacBreak.Rows.Count > 1)
                                    {
                                        fillgrid();
                                        //CmbPageSize.SelectedIndex = 1;
                                        //CmbPageSize.SelectedIndex = 0;
                                        //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                        //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                        //TxtPageNo.Text = "1";
                                        //TxtPageNo.ReadOnly = false;

                                        GrdMacBreak.Col = 2;
                                        fillgrid();



                                    }
                                    else
                                    {
                                        fillgrid();
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                        BtnFirst.Visible = false;
                                        BtnLast.Visible = false;
                                        BtnPrevious.Visible = false;
                                        BtnNext.Visible = false;
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                        fillgrid1();
                                        GrdMacBreak.Col = 2;

                                    }
                                }

                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                            else
                            {
                                MessageBox.Show("Selected Data is Already Deleted", SW.strCompanyName);
                                fillgrid1();
                                CmbPageSize.SelectedIndex = 1;
                                CmbPageSize.SelectedIndex = 0;
                                // this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = false;
                                fillgrid();
                                GrdMacBreak.Col = 2;
                            }
                        }
                    }
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSTransNo.Clear();
                fillgrid1();
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmEmployeeAssigning_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Employee Assigning");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmEmployeeAssigning_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

    }

}

 
            

      
    


