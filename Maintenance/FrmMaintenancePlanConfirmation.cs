using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmMaintenancePlanConfirmation : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DataTable dt1 = new DataTable();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intInc_No, _intInc_No1;
        public FrmMaintenancePlanConfirmation()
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
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "BDMAINLOCATIONNew", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                    case "PreparedBy":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "Employee", "PreparedBy", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                    case "SLocation":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "PlanLocation", "SLocation", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                    case "SConfirmationNo":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "PlanConfirmNo", "SConfirmationNo", TxtMachineCode.Text, TxtSLoc.Text,DTP3.Text, DTP2.Text, "", "", "", "", "");
                        break;
                    case "SMachineCode":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "PlanMachine", "SMachineCode", TxtSConfirmation.Text, TxtSLoc.Text, DTP3.Text, DTP2.Text, "", "", "", "", "");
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
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                  
                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        CodeGen();
                        break;
                    case "PreparedBy":
                        TxtPrepareCode.Text = FrmViewNew.listvar;
                        txtappby.Text = FrmViewNew.ListSubVar;
                        break;
                    case  "SLocation":
                        TxtSLoc.Text = FrmViewNew.listvar;
                        TxtSLocName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "SConfirmationNo":
                        TxtSConfirmation.Text = FrmViewNew.listvar;
                        break;
                    case "SMachineCode":
                        TxtMachineCode.Text = FrmViewNew.listvar;
                        TxtMachineName.Text = FrmViewNew.ListSubVar;
                        break;

                        
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intInc_No = SW.SWGetMaxCode("Tbl_MaintenanceplanConfirmHD", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                txtEntryNo.Text = Convert.ToString(String.Format("{0:D4}", _intInc_No));
                DTP1.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear());
            }
        }

        private void FrmMaintenancePlanConfirmation_Load(object sender, EventArgs e)
        {
            //FlxMainSchedule.Cols[5].Editor = this.DTPs;
            FlxMainSchedule.Cols[5].Editor = this.DTP1;

            //for (int i = FlxMainSchedule.Rows.Fixed; i < FlxMainSchedule.Rows.Count; i++)
            //{
            //    FlxMainSchedule[i, 5] = DateTime.Today;
            //}
        }

        private void txtyear_TextChanged(object sender, EventArgs e)
        {
         
        }

        private void FlxMainSchedule_SetupEditor(object sender, RowColEventArgs e)
        {
            //FlxMainSchedule.Cols[5].Editor = this.DTPs;
            FlxMainSchedule.Cols[5].Editor = this.DTP1;

            if (e.Col == 5)
            {
                if (string.IsNullOrEmpty(Convert.ToString(FlxMainSchedule[e.Row, e.Col])))
                {
                    FlxMainSchedule[e.Row, e.Col] = DateTime.Today;
                }
            }
          
        }

        private void txtappby_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("PreparedBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                FrmV.ShowDialog(this);
            }
        }

        private void txtappby_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label26.Visible = true;
            }
        }

        private void txtappby_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PreparedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                    FrmV.ShowDialog(this);
                }
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void txtappby_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("PreparedBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                FrmV.ShowDialog(this);
            }
        }

        private void txtappby_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label26.Visible = false;
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHp.Visible = true;
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                    FrmV.ShowDialog(this);
                }
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHp.Visible = false;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbMainType.Text != "")
            {
                if (cbomonth.Text != "")
                {
                    if (txtyear.Text != "")
                    {
                        DataTable dt = new DataTable();
                        FlxMainSchedule.Rows.Count = 1;
                        FlxMainSchedule[0, 0] = "SL.No";
                        FlxMainSchedule[0, 1] = "Machine Code";
                        FlxMainSchedule[0, 2] = "Machine Name";
                        FlxMainSchedule[0, 3] = "Company ReferenceNo";
                        FlxMainSchedule[0, 4] = "Maintenance Type";
                        FlxMainSchedule[0, 5] = "Date";
                        FlxMainSchedule[0, 6] = "Start Time";
                        FlxMainSchedule[0, 7] = "End Time";
                        dt = BL.SelectMaintenancePlan("", Convert.ToString(cbomonth.SelectedIndex + 1), txtyear.Text, CmbMainType.Text, "", "Process");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                FlxMainSchedule.Rows.Add();
                                FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 0] = dt.Rows[i]["SLNo"].ToString();
                                FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 1] = dt.Rows[i]["MachineCode"].ToString();
                                FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 2] = dt.Rows[i]["itemname"].ToString();
                                FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 3] = dt.Rows[i]["CompanyReferenceNo"].ToString();
                                FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 4] = dt.Rows[i]["SchType"].ToString();
                                if (dt.Rows[i]["Date"].ToString() != "")
                                {
                                    FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 5] = (Convert.ToDateTime(dt.Rows[i]["Date"]).ToString("dd/MM/yyyy"));
                                }
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Year Should not be empty", SW.strCompanyName);
                        txtyear.Focus();
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Month Should not be empty", SW.strCompanyName);
                    cbomonth.Focus();
                    return;
                }
            }
            else
            {
                MessageBox.Show("Type Should not be empty", SW.strCompanyName);
                CmbMainType.Focus();
                return;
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

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com1 = "";
            DataRow DRow = null;
         
            if (StrAction == "Save")
            {
                CodeGen();
                if (SW.ChkRepeatData("Tbl_MaintenanceplanConfirmHD", "ConfirmationNo", txtEntryNo.Text) == false)
                {
                    return;
                }
            }
            else if (StrAction == "Update")
            {
                _intInc_No = Convert.ToInt32(txtEntryNo.Text.Substring(3, 1));
            }



            DtData.Columns.Add(new DataColumn("ConfirmationNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("MachineCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("MachineName", typeof(String)));
            DtData.Columns.Add(new DataColumn("CompanyRefNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SchType", typeof(String)));
            DtData.Columns.Add(new DataColumn("Date", typeof(String)));
            DtData.Columns.Add(new DataColumn("StartTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("EndTime", typeof(String)));

            if (FlxMainSchedule.Rows.Count > 0 && FlxMainSchedule.Cols.Count > 0)
            {
                for (int i = 1; i < FlxMainSchedule.Rows.Count; i++)
                {

                    if (Convert.ToString(FlxMainSchedule[i, 5]) != "")
                    {
                        DRow = DtData.NewRow();
                        com1 = TxtLocCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text;
                        DRow["ConfirmationNo"] = com1.ToString();
                        DRow["MachineCode"] = Convert.ToString(FlxMainSchedule[i, 1]);
                        DRow["MachineName"] = Convert.ToString(FlxMainSchedule[i, 2]);
                        DRow["CompanyRefNo"] = Convert.ToString(FlxMainSchedule[i, 3]);
                        DRow["SchType"] = Convert.ToString(FlxMainSchedule[i, 4]);
                        DRow["Date"] = Convert.ToString(FlxMainSchedule[i, 5]);
                        DRow["StartTime"] = Convert.ToString(Convert.ToDateTime(FlxMainSchedule[i, 6]).ToString("HH:mm"));
                        DRow["EndTime"] = Convert.ToString(Convert.ToDateTime(FlxMainSchedule[i, 7]).ToString("HH:mm"));
                        DtData.Rows.Add(DRow);
                    }
                }
            }
            DtAllocate = DtData;


            com1 = TxtLocCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text;
            DtInsert = BL.InsertMaintenancePlan(com1.ToString(),DTP1.Text,TxtLocCode.Text,TxtPrepareCode.Text,cbomonth.Text,txtyear.Text,Convert.ToString(_intInc_No), MdlAuto.StrAccYear,MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate,Type,CmbMainType.Text);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);

            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + Convert.ToString(com1) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                int Rowcount = FlxMainSchedule.Rows.Count;
                FlxMainSchedule.Rows.Count = Rowcount;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Maintenance", "Maintenance Plan Confirmation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP1.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CodeGen();
                cbomonth.SelectedIndex = -1;
                FlxMainSchedule.Rows.Count = 1;
                DTP1.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CmbMainType.SelectedIndex = -1;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                int count = 0;
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    if (SW.ValidateForm(this))
                    {
                        if (FlxMainSchedule.Rows.Count > 0 && FlxMainSchedule.Cols.Count > 0)
                        {
                            for (int i = 1; i < FlxMainSchedule.Rows.Count; i++)
                            {

                                if (Convert.ToString(FlxMainSchedule[i, 5]) != "")
                                {
                                    count = count + 1;
                                }
                                else
                                {
                                    count = count + 0;
                                }

                            }
                        }
                        if (count == 0)
                        {
                            MessageBox.Show("Please select any one date", SW.strCompanyName);
                            FlxMainSchedule.Select(1, 5);
                            return;
                        }

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            StrAction = "Cancel";
                            SW.SWFormButtonStatus(this, StrAction);
                            SW.SWCntrlsClear(this);
                        }
                    }

                }
                else
                {
                    StrAction = "Update";
                    if (BtnSubmit.Text != "&Submit")
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                StrAction = "Cancel";
                                SW.SWFormButtonStatus(this, StrAction);
                                SW.SWCntrlsClear(this);
                            }
                        }

                    }
                }

            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

        }

        private void DTP1_Validated(object sender, EventArgs e)
        {

        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (DTP3.Text != "")
                {
                    if (DTP2.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(DTP2.Text), Convert.ToDateTime(DTP3.Text), "To Date") == false)
                        {
                            DTP3.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                            DTP3.Focus();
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (DTP2.Text != "")
                {
                    if (DTP3.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(DTP3.Text), Convert.ToDateTime(DTP2.Text), "From Date") == false)
                        {
                            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            }
                            DTP2.Focus();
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
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Maintenance", "Maintenance Plan Confirmation");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                cbomonth.SelectedIndex = -1;
                SW.SWCntrlsClear(this);
                FlxMainSchedule.Rows.Count = 1;
                DTP1.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                BtnProcess.Enabled = true;
                CmbMainType.SelectedIndex = -1;
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            DTP3.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            fillgrid();
        }
        private void fillgrid()
        {
            SFlxGrdMainSch.Rows.Count = 1;
            DataTable dtfill = new DataTable();
            dtfill = BL.SelectMaintenancePlan("", "", "", "", "", "Fillgrid");
            if (dtfill.Rows.Count > 0)
            {
                for (int i = 0; i < dtfill.Rows.Count; i++)
                {
                    SFlxGrdMainSch.Rows.Add();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 0] = dtfill.Rows[i]["SLNo"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 1] = dtfill.Rows[i]["ConfirmationNo"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 2] = dtfill.Rows[i]["ConfirmationDate"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 3] = dtfill.Rows[i]["Month"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 4] = dtfill.Rows[i]["Year"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 5] = dtfill.Rows[i]["MachineCode"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 6] = dtfill.Rows[i]["MachineName"].ToString();
                }
            }
        
        }
        private void ShowAll()
        {
            SFlxGrdMainSch.Rows.Count = 1;
            DataTable dtfill = new DataTable();
            dtfill = BL.SelectMaintenancePlan("", "", "", "", "", "Showall");
            if (dtfill.Rows.Count > 0)
            {
                for (int i = 0; i < dtfill.Rows.Count; i++)
                {
                    SFlxGrdMainSch.Rows.Add();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 0] = dtfill.Rows[i]["SLNo"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 1] = dtfill.Rows[i]["ConfirmationNo"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 2] = dtfill.Rows[i]["ConfirmationDate"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 3] = dtfill.Rows[i]["Month"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 4] = dtfill.Rows[i]["Year"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 5] = dtfill.Rows[i]["MachineCode"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 6] = dtfill.Rows[i]["MachineName"].ToString();
                }
            }
        }

        private void cbomonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
            {
                txtyear.Text = SW.AccountYear().Substring(5, 4);
            }
            else
            {
                txtyear.Text =  Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
            FlxMainSchedule.Rows.Count = 1;
        }

        private void Btnshow_Click(object sender, EventArgs e)
        {
            ShowAll();
        }
        private void DisplayHeaderTable(String EntryNo)
        {
            DataTable DtHd = new DataTable();
            DtHd = BL.SelectMaintenancePlan(EntryNo, "", "", "", "", "SelectHD");
            if (DtHd.Rows.Count > 0)
            {
                TxtLocCode.Text = DtHd.Rows[0]["LocationCode"].ToString();
                TxtLocName.Text = DtHd.Rows[0]["LocationName"].ToString();
                cbomonth.Text = DtHd.Rows[0]["Month"].ToString();
                txtyear.Text = DtHd.Rows[0]["Year"].ToString();
                DTP1.Text = DtHd.Rows[0]["ConfirmationDate"].ToString();
                txtappby.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", DtHd.Rows[0]["PreparedBy"].ToString());
                TxtPrepareCode.Text = DtHd.Rows[0]["PreparedBy"].ToString();
                CmbMainType.Text = DtHd.Rows[0]["MainType"].ToString();
            }
        }
        private void DisplayDtTable(String EntryNo)
        {
            FlxMainSchedule.Rows.Count=1;
            DataTable DtDt = new DataTable();
            DtDt = BL.SelectMaintenancePlan(EntryNo, "", "", "", "", "SelectDt");
            if (DtDt.Rows.Count > 0)
            {
                for (int i = 0; i < DtDt.Rows.Count; i++)
                {
                    FlxMainSchedule.Rows.Add();
                    FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 0] = DtDt.Rows[i]["SLNo"].ToString();
                    FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 1] = DtDt.Rows[i]["MachineCode"].ToString();
                    FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 2] = DtDt.Rows[i]["MachineName"].ToString();
                    FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 3] = DtDt.Rows[i]["CompanyRefNo"].ToString();
                    FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 4] = DtDt.Rows[i]["MaintenanceType"].ToString();
                    FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 5] = (Convert.ToDateTime(DtDt.Rows[i]["Date"]).ToString("dd/MM/yyyy"));
                    FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 6] = DtDt.Rows[i]["StartTime"].ToString();
                    FlxMainSchedule[FlxMainSchedule.Rows.Count - 1, 7] = DtDt.Rows[i]["EndTime"].ToString();
                }
            }
        }

        private void SFlxGrdMainSch_MouseClick(object sender, MouseEventArgs e)
        {
            if (SFlxGrdMainSch.MouseRow > 0)
            {
                int selectedRow = SFlxGrdMainSch.Row;
                if (SFlxGrdMainSch.ColSel == 7)
                {
                    SW.SetFunctionalrights("Maintenance", "Maintenance Plan Confirmation");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    string sp = (Convert.ToString(SFlxGrdMainSch[selectedRow, 1]));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    txtEntryNo.Text = sps[0].Substring(sps[0].Length - 4, 4);
                    txtAccYear.Text = sps[1].ToString();
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    DisplayHeaderTable(Convert.ToString(SFlxGrdMainSch[selectedRow, 1]));
                   // BtnProcess.Enabled = false;
                    DisplayDtTable(Convert.ToString(SFlxGrdMainSch[selectedRow, 1]));
                    tabControl1.SelectedTab = Tbadd;
                    SFlxGrdMainSch.Col = 1;
                    TxtLocCode.Focus();
                }

                else if (SFlxGrdMainSch.ColSel == 8)
                {
                        SW.SetFunctionalrights("Maintenance", "Maintenance Plan Confirmation");
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String DSchNo = Convert.ToString(SFlxGrdMainSch[selectedRow, 1]);
                            string TempSchNo = SW.SWGet_Name("ConfirmationNo", "Tbl_MaintenanceplanConfirmHD", "ConfirmationNo", DSchNo);
                            if (DSchNo == TempSchNo)
                            {
                                SW.SWCntrlsClear(this);
                                StrAction = "Delete";
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectMaintenancePlan(Convert.ToString(SFlxGrdMainSch[selectedRow, 1]), "", "", "", "", "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    FlxMainSchedule.Rows.Count = 1;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Cancel";
                                    SW.SWFormButtonStatus(this, "Cancel");
                                    TxtLocCode.Focus();
                                    fillgrid();
                                    TxtSLoc.Focus();

                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                            else
                            {
                                MessageBox.Show("Selected Data is Already Deleted", SW.strCompanyName);
                                fillgrid();
                                TxtSLoc.Focus();
                            }
                        }
                    
                }

            }

        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            SFlxGrdMainSch.Rows.Count = 1;
            DataTable dtfill = new DataTable();
            dtfill = BL.SelectMaintenancePlan(TxtSConfirmation.Text, DTP3.Text, DTP2.Text, TxtSLoc.Text, TxtMachineCode.Text, "Get");
            if (dtfill.Rows.Count > 0)
            {
                for (int i = 0; i < dtfill.Rows.Count; i++)
                {
                    SFlxGrdMainSch.Rows.Add();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 0] = dtfill.Rows[i]["SLNo"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 1] = dtfill.Rows[i]["ConfirmationNo"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 2] = dtfill.Rows[i]["ConfirmationDate"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 3] = dtfill.Rows[i]["Month"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 4] = dtfill.Rows[i]["Year"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 5] = dtfill.Rows[i]["MachineCode"].ToString();
                    SFlxGrdMainSch[SFlxGrdMainSch.Rows.Count - 1, 6] = dtfill.Rows[i]["MachineName"].ToString();
                }
            }
        
        }

        private void TxtSLoc_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
            FrmV.ShowDialog(this);

        }

        private void TxtSLoc_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                    FrmV.ShowDialog(this);
                }
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtSLoc_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;

        }

        private void TxtSLoc_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtSLoc_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtSConfirmation_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SConfirmationNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
            FrmV.ShowDialog(this);
        }

        private void TxtSConfirmation_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SConfirmationNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                    FrmV.ShowDialog(this);
                }
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

        }

        private void TxtSConfirmation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SConfirmationNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtSConfirmation_Enter(object sender, EventArgs e)
        {
            label10.Visible = true;
        }

        private void TxtSConfirmation_Leave(object sender, EventArgs e)
        {
            label10.Visible = false;
        }

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SMachineCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
            FrmV.ShowDialog(this);
        }

        private void TxtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SMachineCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                    FrmV.ShowDialog(this);
                }
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

        }

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SMachineCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanConfirm");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;

        }

        private void TxtMachineCode_Enter(object sender, EventArgs e)
        {
            label11.Visible = true;
        }

        private void TxtMachineCode_Leave(object sender, EventArgs e)
        {
            label11.Visible = false;
        }


    }
}
