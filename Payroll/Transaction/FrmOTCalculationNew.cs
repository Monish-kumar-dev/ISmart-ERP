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
    public partial class FrmOTCalculationNew : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable DtDetail = new DataTable();
        String StrAction, StrErrorResult;
        int TmpData = 0, _intIncNo;
        public FrmOTCalculationNew()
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
        private void FrmOTCalculationNew_Load(object sender, EventArgs e)
        {
    

            CodeGen();
            
            SW.SetFunctionalrights("HR", "OverTime Calculation");
            StrAction = "Save";

            SW.SWFormButtonStatus(this, "Save");
            //SW.SetFunctionalrights("HR", "OverTime Calculation");
            SW.SWFormColor(this);
            TxtLocationCode.Focus();
            CmbMonth.SelectedIndex = -1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        protected void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode1("Tbl_OTCalculationNewHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
                        TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtEntryDate.Text = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtEntryDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtEntryDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }

                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void FrmOTCalculationNew_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FrmOTCalculationNew_FormClosing(object sender, FormClosingEventArgs e)
        {
           // SW.SetFunctionalrights("HR", "OT Calculation");
            SW.SetFunctionalrights("HR", "OverTime Calculation");
            e.Cancel = true;
            BtnCancel_Click("Cancel", e);
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCalculationNew");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblF1.Visible = true;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCalculationNew");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCalculationNew");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        SW.SWComSearch("select Distinct a.WorkingLocation,b.LocationName from Tbl_EmployeeMaster a,Tbl_Location b where b.LocationCode=a.WorkingLocation", "Location", "a.WorkingLocation", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "FromDate":
                        SW.SWComSearch("select distinct FromDate,ToDate from Tbl_OTCalculationNewHd where LocationCode='" + TxtSLocationCode.Text + "' ", "FromDate", "FromDate", "ToDate", this, "where", "From Date", "To Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location1":
                        SW.SWComSearch("select Distinct a.LocationCode,b.LocationName from Tbl_OTCalculationNewHd a,Tbl_Location b where b.LocationCode=a.LocationCode", "Location1", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;

                    case "FromDate":
                        TxtsFromDate.Text = Convert.ToDateTime(FrmView.listvar).ToString("dd/MM/yyyy");
                        TxtSToDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        break;
                    case "Location1":
                        TxtSLocationCode.Text = FrmView.listvar;
                        textBox1.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblF1.Visible = false;
        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtFromDate_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (SW.ValidateLeafYear(TxtFrom) == false)
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Clear();

                        }
                    }
                }
                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtFrom.Clear();
                }
            }
        }

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void TxtToDate_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Clear();
                    }
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtTo.Clear();
                }
            }
        }

        private void dpkFromDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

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

        private void dpkFromDate_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (dpkFromDate.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(dpkFromDate.Text).ToString("dd/MM/yyyy");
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

        private void dPkTodate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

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

        private void dPkTodate_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (dPkTodate.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(dPkTodate.Text).ToString("dd/MM/yyyy");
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            this.FlxGrdSalaryProcess.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Select the location", SW.strCompanyName);
                return;
            }
            if (TxtFrom.Text == "")
            {
                MessageBox.Show("Select the From Date", SW.strCompanyName);
                return;
            }
            if (TxtTo.Text == "")
            {
                MessageBox.Show("Select the To Date", SW.strCompanyName);
                return;
            }

            DateTime d1 = Convert.ToDateTime(TxtTo.Text);
            DateTime d2 = Convert.ToDateTime(TxtFrom.Text);
            double Totaldays = (d1 - d2).TotalDays;

            if (Totaldays >= 31)
            {
                MessageBox.Show("Maximum 31 days allowed", SW.strCompanyName);
                return;
            }
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectOTCalculationNew(TxtLocationCode.Text, CmbMonth.Text, TxtYear.Text, "CheckRepeat");
            if (Convert.ToInt32(dt1.Rows[0]["CheckRepeat"]) > 0)
            {
                MessageBox.Show("This Month already Processed!!!", SW.strCompanyName);
                return;
            }
            DataTable dt = new DataTable();
            dt = BL.SelectOTCalculationNew1(TxtLocationCode.Text, TxtFrom.Text, TxtTo.Text, "");
            FlxGrdSalaryProcess.Rows.Count = 1;
            FlxGrdSalaryProcess.Cols.Count = 10;
           
            if (dt.Rows.Count > 0)
            {
                FlxGrdSalaryProcess[0, 3] = "Total OT";
                FlxGrdSalaryProcess[0, 4] = "Absent hour";
                FlxGrdSalaryProcess[0, 5] = "DOT Hrs";
                FlxGrdSalaryProcess[0, 6] = "AOT Hrs";
                FlxGrdSalaryProcess[0, 7] = "DOT Amount";
                FlxGrdSalaryProcess[0, 8] = "AOT Amount";
                FlxGrdSalaryProcess[0, 9] = "Total OT Amount";
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    FlxGrdSalaryProcess.Rows.Add();
                    FlxGrdSalaryProcess[i, 1] = dt.Rows[i - 1]["EmployeeCode"].ToString();
                    FlxGrdSalaryProcess[i, 2] = dt.Rows[i - 1]["EmployeeName"].ToString();
                    FlxGrdSalaryProcess[i, 3] = dt.Rows[i - 1]["TotalOt"].ToString();
                    FlxGrdSalaryProcess[i, 4] = dt.Rows[i - 1]["Obsenthour"].ToString();
                    FlxGrdSalaryProcess[i, 5] = dt.Rows[i - 1]["ActOt"].ToString();
                    FlxGrdSalaryProcess[i, 6] = dt.Rows[i - 1]["SingleOt"].ToString();
                    FlxGrdSalaryProcess[i, 7] = dt.Rows[i - 1]["ActAmt"].ToString();
                    FlxGrdSalaryProcess[i, 8] = dt.Rows[i - 1]["SingleAmt"].ToString();
                    FlxGrdSalaryProcess[i, 9] = dt.Rows[i - 1]["TotalOtAmount"].ToString();
                }
                FlxGrdSalaryProcess.AutoSizeCols();
                SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                FlxGrdSalaryProcess.AllowEditing = false;
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlxGrdSalaryProcess.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void TblOT_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TblOT.SelectedTab.Text == "Edit")
            {
                FillGrid("");
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);

                    TxtLocationCode.Enabled = true;
                    TxtFrom.Text = "";
                    TxtTo.Text = "";
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
            }
        }

        private void FillGrid(string Type)
        {
            DataTable dt = new DataTable();
            if (Type == "")
            {
                dt = BL.SelectOTCalculationNew(TxtSLocationCode.Text, TxtsFromDate.Text, TxtSToDate.Text, "Fill");
            }
            else
            {
                dt = BL.SelectOTCalculationNew(TxtSLocationCode.Text, Convert.ToDateTime(TxtsFromDate.Text).ToString("yyyy/MM/dd"), Convert.ToDateTime(TxtSToDate.Text).ToString("yyyy/MM/dd"), "TextChanged");
            }
            FlxSOTConfirmation.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int count = 1; count <= dt.Rows.Count; count++)
                {
                    FlxSOTConfirmation.Rows.Add();
                    FlxSOTConfirmation[count, 1] = dt.Rows[count - 1]["LocationCode"].ToString();
                    FlxSOTConfirmation[count, 2] = dt.Rows[count - 1]["EntryNo"].ToString();
                    FlxSOTConfirmation[count, 3] = dt.Rows[count - 1]["FromDate"];
                    FlxSOTConfirmation[count, 4] = dt.Rows[count - 1]["ToDate"];
                }
                SW.SWRowHeaderNocomp(FlxSOTConfirmation);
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
                    if (Convert.ToString(FlxGrdSalaryProcess[1, 1]) != "")
                    {
                        if (Convert.ToString(FlxGrdSalaryProcess[2, 1]) != "")
                        {

                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Employee Code should not be empty", SW.strCompanyName);
                        FlxGrdSalaryProcess.Select(1, 1);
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
            DataTable dt = new DataTable();
            DataTable dtData = new DataTable();
            DataTable dtallowcate = new DataTable();
            DataRow DtRow = null;

            dtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            dtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("TotalOt", typeof(String)));
            dtData.Columns.Add(new DataColumn("Obsenthour", typeof(String)));
            dtData.Columns.Add(new DataColumn("ActOt", typeof(String)));
            dtData.Columns.Add(new DataColumn("SingleOt", typeof(String)));
            dtData.Columns.Add(new DataColumn("ActAmt", typeof(String)));
            dtData.Columns.Add(new DataColumn("SingleAmt", typeof(String)));
            dtData.Columns.Add(new DataColumn("TotalOTAmount", typeof(String)));
            dtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            
            for (int i = 1; i < FlxGrdSalaryProcess.Rows.Count; i++)
            {
                //int TmpCount = 0;
                //for (int k = 0; k < TmpData; k++)
                //{
                    DtRow = dtData.NewRow();
                    DtRow["EntryNo"] = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
                    DtRow["EmployeeCode"] = FlxGrdSalaryProcess[i, 1];
                    DtRow["TotalOt"] = FlxGrdSalaryProcess[i, 3];
                    DtRow["Obsenthour"] = FlxGrdSalaryProcess[i, 4];
                    DtRow["ActOt"] = FlxGrdSalaryProcess[i, 5];
                    DtRow["SingleOt"] = FlxGrdSalaryProcess[i, 6];
                    DtRow["ActAmt"] = FlxGrdSalaryProcess[i, 7];
                    DtRow["SingleAmt"] = FlxGrdSalaryProcess[i, 8];
                    DtRow["TotalOTAmount"] = FlxGrdSalaryProcess[i, 9];
                    DtRow["SINO"] = Convert.ToInt16(i + 1);
                    dtData.Rows.Add(DtRow);
                    dtallowcate = dtData;
                    //TmpCount += 3;
                //}
            }

            dt = BL.InsertOTCalculationNew(Type, TxtFrom.Text, TxtTo.Text, TxtLocationCode.Text, TxtAccYear.Text, _intIncNo, TxtEntryDate.Text,
                TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text,dtallowcate,CmbMonth.Text,TxtYear.Text,Convert.ToInt16(CmbMonth.SelectedIndex +1) );

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
               // SW.SetFunctionalrights("HR", "OT Calculation");
                SW.SetFunctionalrights("HR", "OverTime Calculation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FlxGrdSalaryProcess.Rows.Count = 1;
                FlxGrdSalaryProcess.Rows.Count = 2;
                TxtLocationCode.Enabled = true;
                TxtFrom.Enabled = true;
                TxtTo.Enabled = true;
                dpkFromDate.Enabled = true;
                dPkTodate.Enabled = true;
                BtnProcess.Enabled = true;
                TxtLocationCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("HR", "OverTime Calculation");
                //SW.SetFunctionalrights("HR", "OT Calculation");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                TxtLocationCode.Enabled = true;
                TxtFrom.Enabled = true;
                TxtTo.Enabled = true;
                dpkFromDate.Enabled = true;
                dPkTodate.Enabled = true;
                BtnProcess.Enabled = true;
                TxtLocationCode.Clear();
                CmbMonth.SelectedIndex = -1;
                FlxGrdSalaryProcess.Rows.Count = 2;
                TxtLocationCode.Focus();
            }
        }

        private void TxtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCalculationNew");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;

                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCalculationNew");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCalculationNew");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void TxtsFromDate_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text != "")
                {
                    Callsearch("FromDate");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCalculationNew");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Emoty", SW.strCompanyName);
                    return;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void TxtsFromDate_Enter(object sender, EventArgs e)
        {
            label4.Visible = true;
        }

        private void TxtsFromDate_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;

                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("FromDate");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCalculationNew");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Emoty", SW.strCompanyName);
                    return;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtsFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("FromDate");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OTCalculationNew");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Emoty", SW.strCompanyName);
                    return;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsFromDate_Leave(object sender, EventArgs e)
        {
            label4.Visible = false;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            FillGrid("TextChanged");
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid("");
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtsFromDate.Clear();
            TxtSToDate.Clear();
            TxtSLocationCode.Clear();
            textBox1.Clear();
            FillGrid("");
        }

        private void FlxSOTConfirmation_MouseClick(object sender, MouseEventArgs e)
        {
            //int CurrentRow = FlxSOTConfirmation.Row;
            //int CurrentRow1 = FlxSOTConfirmation.MouseRow;
            //if (CurrentRow >= 1 && CurrentRow1 > 0)
            //{
                //if (Convert.ToString(FlxSOTConfirmation[CurrentRow, 1]) != "")
                //{
                    if (FlxSOTConfirmation.ColSel == 5)
                    {
                      
                        SW.SetFunctionalrights("HR", "OverTime Calculation");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 2]);
                        string[] no = sp.Split('/');
                        TxtEntryNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        TxtAccYear.Text = no[1];
                        FlxGrdSalaryProcess.Rows.Count = 2;
                     
                        DisplayHt();
                        DisplayDt();
                        TblOT.SelectedTab = Add;
                        FlxSOTConfirmation.Col = 1;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (FlxSOTConfirmation.ColSel == 6)
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectOTCalculationNew(Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 2]), Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 3]), Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 4]), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            FlxSOTConfirmation.Col = 1;
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                SW.SetFunctionalrights("HR", "OverTime Calculation");
                                StrAction = "Cancel";
                                SW.SWFormButtonStatus(this, StrAction);
                                SW.SWCntrlsClear(this);
                                StrAction = "Save";
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid("");
                        }
                        FlxSOTConfirmation.Col = 1;
                    }
                //}
            //}
        }

        private void DisplayDt()
        {
            try
            {
                DataTable dt = new DataTable();
                    dt = BL.SelectOTCalculationNew(Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 2]), "","", "selectDt");
                   
                    FlxGrdSalaryProcess.Rows.Count = 2;
                    FlxGrdSalaryProcess.Cols.Count = 10;
                    if (dt.Rows.Count > 0)
                    {
                        FlxGrdSalaryProcess[0, 3] = "Total OT";
                        FlxGrdSalaryProcess[0, 4] = "Absent Hour";
                        FlxGrdSalaryProcess[0, 5] = "AOT Hrs";
                        FlxGrdSalaryProcess[0, 6] = "DOT Hrs";
                        FlxGrdSalaryProcess[0, 7] = "AOT Amount";
                        FlxGrdSalaryProcess[0, 8] = "DOT Amount";
                        FlxGrdSalaryProcess[0, 9] = "Total OT Amount";
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess.Rows.Add();
                            FlxGrdSalaryProcess[i, 1] = dt.Rows[i - 1]["EmployeeCode"].ToString();
                            FlxGrdSalaryProcess[i, 2] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i - 1]["EmployeeCode"].ToString());
                            FlxGrdSalaryProcess[i, 3] = dt.Rows[i - 1]["TotalOt"].ToString();
                            FlxGrdSalaryProcess[i, 4] = dt.Rows[i - 1]["Obsenthour"].ToString();
                            FlxGrdSalaryProcess[i, 5] = dt.Rows[i - 1]["ActOt"].ToString();
                            FlxGrdSalaryProcess[i, 6] = dt.Rows[i - 1]["SingleOt"].ToString();
                            FlxGrdSalaryProcess[i, 7] = dt.Rows[i - 1]["ActAmt"].ToString();
                            FlxGrdSalaryProcess[i, 8] = dt.Rows[i - 1]["SingleAmt"].ToString();
                            FlxGrdSalaryProcess[i, 9] = dt.Rows[i - 1]["TotalOtAmount"].ToString();
                        }
                        FlxGrdSalaryProcess.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                    }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayHt()
        {
            try
            {
                DataTable ds = new DataTable();
                ds = BL.SelectOTCalculationNew(Convert.ToString(FlxSOTConfirmation[FlxSOTConfirmation.Row, 2]), "", "", "SelectHd");
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    TxtLocationCode.Text = ds.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    TxtEntryDate.Text = ds.Rows[0]["EntryDate"].ToString();
                  //  TxtEntryNo.Text = ds.Rows[0]["EntryNo"].ToString();
                    TxtFrom.Text = Convert.ToDateTime(ds.Rows[0]["FromDate"]).ToString("dd/MM/yyyy");
                    TxtTo.Text = Convert.ToDateTime(ds.Rows[0]["ToDate"]).ToString("dd/MM/yyyy");
                    TxtYear.Text = ds.Rows[0]["OTYear"].ToString();
                    CmbMonth.Text = ds.Rows[0]["OTMonth"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    SW.NumbersOnly(TxtYear.Text, e);
                }
                else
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

        private void TxtYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtYear.Text != "")
                {
                    if (TxtYear.Text.Length == 4)
                    {
                        //if (StrAction == "Save")
                        //{
                        //    if (SW.ChkRepeatDataThree("Tbl_SalaryProcess", "PMonth", CmbMonth.Text, "PYear", TxtYear.Text,"Category",CmbCategory.Text) == false)
                        //    {
                        //        MessageBox.Show("Already process for this month", CompanyName);
                        //        TxtYear.Clear();
                        //        TxtYear.Focus();
                        //        return;
                        //    }
                        //}
                    }
                    else
                    {
                        MessageBox.Show("Enter Valid Year", CompanyName);
                        TxtYear.Clear();
                        TxtYear.Focus();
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

        private void TxtYear_TextChanged(object sender, EventArgs e)
        {
            try
            {
                FlxGrdSalaryProcess.Rows.Count = 1;
                FlxGrdSalaryProcess.Rows.Count = 2;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOTCalculationNew_Activated(object sender, EventArgs e)
        {

        }
    }
}
