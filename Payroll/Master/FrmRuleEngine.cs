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
    public partial class FrmRuleEngine : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        int Symbol = 0, Element = 0, Number = 0;
        int StartDate = 1;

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

        public FrmRuleEngine()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {

                case "Element":
                    SW.SWComSearch("select distinct ElementCode,Description from Tbl_PayElementMaster where ElementCode not in(select ElementCode from RuleEngineHd)", "Element", "ElementCode", "Description", this, "where", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "GridElement":
                    SW.SWComSearch("select distinct ElementCode,Description from Tbl_PayElementMaster", "GridElement", "ElementCode", "Description", this, "", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SElement":
                    SW.SWComSearch("Select a.ElementCode,b.Description from RuleEngineHd a,Tbl_PayElementMaster b where a.ElementCode=b.ElementCode", "SElement", "a.ElementCode", "b.Description", this, "where", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Element":
                    TxtElementCode.Text = FrmView.listvar;
                    TxtElementName.Text = FrmView.ListSubVar;
                    break;
                case "GridElement":
                    int RowCount = FlxPayslipOrder.Row;
                    if (SW.SWFlexGridCheckReapted(FlxPayslipOrder, FrmView.listvar, 1))
                    {
                        FlxPayslipOrder.Rows[RowCount][1] = FrmView.listvar;
                        FlxPayslipOrder.Rows[RowCount][2] = FrmView.ListSubVar;
                        FlxPayslipOrder.Select(RowCount, 3);
                    }
                    else
                    {
                        MessageBox.Show("Element Code Already Exists", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNoComp(FlxPayslipOrder);
                    break;

                case "SElement":
                    TxtSElementCode.Text = FrmView.listvar;
                    TxtSElementName.Text = FrmView.ListSubVar;
                    break;
            }

        }

        private void TxtElementCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Element");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RuleEngine");
            FrmV.ShowDialog(this);
        }

        private void TxtElementCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Element");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RuleEngine");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtElementCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Element");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RuleEngine");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtElementCode_FontChanged(object sender, EventArgs e)
        {

        }

        private void TxtElementCode_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void TxtElementCode_Enter(object sender, EventArgs e)
        {
            LblHelp1.Visible = true;
        }

        private void FillListElement()
        {
            DataTable DT = new DataTable();
            DT = BL.SelectRuleEngine("ElementCode", "");
            if (DT.Rows.Count > 0)
            {
                LbElementCode.Items.Clear();
                for (int counter = 0; counter < DT.Rows.Count; counter++)
                {
                    LbElementCode.Items.Add(DT.Rows[counter]["ElementCode"] + " | " + DT.Rows[counter]["Description"]);
                }
            }
        }

        private void FrmRuleEngine_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            Color a = ColorTranslator.FromHtml("#E4EEFA");
            tabControl1.BackColor = a;
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtWoredHalftimeMin.Text = "0";
            txtPrensentMin.Text = "0";
            FillListElement();
            FillPaySlip();
            DisplayDtTable();
            TxtElementCode.Focus();
            if (CmbLateType.Text == "Actual")
            {
                TxtDeductionMin.Enabled = false;
                TxtDeductionHours.Enabled = false;
            }
            else
            {
                TxtDeductionMin.Enabled = true;
                TxtDeductionHours.Enabled = true;
            }
        }

        private void FlxPayslipOrder_DoubleClick(object sender, EventArgs e)
        {
            if (FlxPayslipOrder.MouseCol >= 1 && FlxPayslipOrder.MouseRow >= 1)
            {
                if (FlxPayslipOrder.Col == 1 )
                {
                    Callsearch("GridElement");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RuleEngine");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void FlxPayslipOrder_KeyDown(object sender, KeyEventArgs e)
        {

            if (FlxPayslipOrder.ColSel == 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("GridElement");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RuleEngine");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }

            if (e.KeyCode == Keys.F2)
            {
                if (FlxPayslipOrder.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxPayslipOrder);
                    SW.SWRowHeaderNocomp(FlxPayslipOrder);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxPayslipOrder);
                SW.SWRowHeaderNocomp(FlxPayslipOrder);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxPayslipOrder, FlxPayslipOrder.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlxPayslipOrder);
            }
        }

        private void FlxPayslipOrder_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (FlxPayslipOrder.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("GridElement");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RuleEngine");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }

        }

        private void FlxPayslipOrder_Enter(object sender, EventArgs e)
        {
            FlxPayslipOrder.Select(1, 1);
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
                    if (SW.SWFlxGridValidate(FlxPayslipOrder))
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertRuleEngine(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertRuleEngine(StrFlagtype);
            }
        }

        private void InsertRuleEngine(String Type)
        {
            DataTable dt = new DataTable();
            DataTable dtData = new DataTable();
            DataTable dtallowcate = new DataTable();
            DataRow DtRow = null;

            dtData.Columns.Add(new DataColumn("ElementCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("Order", typeof(int)));
            dtData.Columns.Add(new DataColumn("Actual", typeof(int)));
            dtData.Columns.Add(new DataColumn("SalaryOrder", typeof(int)));
            dtData.Columns.Add(new DataColumn("Editable", typeof(int)));
            dtData.Columns.Add(new DataColumn("Arrear", typeof(int)));

            for (int i = 1; i < FlxPayslipOrder.Rows.Count; i++)
            {
                DtRow = dtData.NewRow();

                DtRow["ElementCode"] = FlxPayslipOrder[i, 1];
                DtRow["Order"] = FlxPayslipOrder[i, 3];
                DtRow["Actual"] =Convert.ToInt16(FlxPayslipOrder[i, 4]);
                DtRow["SalaryOrder"] = Convert.ToInt16(FlxPayslipOrder[i, 5]);
                DtRow["Editable"] = Convert.ToInt16(FlxPayslipOrder[i, 6]);
                DtRow["Arrear"] = Convert.ToInt16(FlxPayslipOrder[i, 7]);
                dtData.Rows.Add(DtRow);
                dtallowcate = dtData;
            }
            int a = 0;
            if (ChkisNonPaid.Checked == true)
            {
                a = 1;
            }
            else
            {
                a = 0;
            }

            if (TxtMaxLimit.Text == "")
            {
                TxtMaxLimit.Text = "0.00";
            }

            //dt = BL.InsertRuleEngine(TxtElementCode.Text, TxtFormula.Text, dtData, Type, MdlAuto.StrUserName, CmbType.Text, CmbProcedure.Text, NUDLatePeriod.Value,
            //    NUDLateCount.Value, numericUpDown1.Value, comboBox1.Text, Convert.ToInt16(ChkRoundOT.Checked), Convert.ToInt16(ChkOt.Checked), Convert.ToInt16(RbnRound.Checked), TxtWoredHalftimeMin.Text, txtPrensentMin.Text
            //    , Convert.ToInt16(ChkLeaveOtLunchDudution.Checked), TxtMinEligibleCo.Text, Convert.ToDouble(TxtNonPaidSunday.Text),  Convert.ToInt16(a),
            //     Convert.ToInt16(StartDate), Convert.ToInt16(!string.IsNullOrEmpty(TxtOtRadius.Text)), TxtMaxLimit.Text, Convert.ToInt16(ChkAttendanceBonus.Checked), Convert.ToInt16(Rbnceiling.Checked), Convert.ToInt16(RbnFloor.Checked)
            //    , CmbLateType.Text, Convert.ToInt16(!string.IsNullOrEmpty(TxtDeductionMin.Text)), Convert.ToInt16(!string.IsNullOrEmpty(TxtPermissionDay.Text)), Convert.ToInt16(!string.IsNullOrEmpty(TxtMaxPerMin.Text)), Convert.ToInt16(!string.IsNullOrEmpty(TxtMaxPerSingleMin.Text)), Convert.ToInt16(!string.IsNullOrEmpty(TxtOTStartTimeRadius.Text))
            //    , Convert.ToInt16(ChkShift.Checked), Convert.ToInt16(!string.IsNullOrEmpty(Txttime.Text)), numericUpDown2.Value, Convert.ToInt16(Chkotbaseondept.Checked), CmbLatededutionType.Text, TxtLateMinutes.Text);


            dt = BL.InsertRuleEngine(TxtElementCode.Text, TxtFormula.Text, dtData, Type, MdlAuto.StrUserName, CmbType.Text, CmbProcedure.Text, NUDLatePeriod.Value,
               NUDLateCount.Value, numericUpDown1.Value, comboBox1.Text, Convert.ToInt16(ChkRoundOT.Checked), Convert.ToInt16(ChkOt.Checked), Convert.ToInt16(RbnRound.Checked), TxtWoredHalftimeMin.Text, txtPrensentMin.Text
               , Convert.ToInt16(ChkLeaveOtLunchDudution.Checked), TxtMinEligibleCo.Text, Convert.ToDouble(TxtNonPaidSunday.Text), Convert.ToInt16(a),
                Convert.ToInt16(StartDate), Convert.ToInt16(!string.IsNullOrEmpty(TxtOtRadius.Text)), TxtMaxLimit.Text, Convert.ToInt16(ChkAttendanceBonus.Checked), Convert.ToInt16(Rbnceiling.Checked), Convert.ToInt16(RbnFloor.Checked)
               , CmbLateType.Text, Convert.ToInt16(TxtDeductionMin.Text), Convert.ToInt16(TxtPermissionDay.Text), Convert.ToInt16(TxtMaxPerMin.Text), Convert.ToInt16(TxtMaxPerSingleMin.Text), Convert.ToInt16(TxtOTStartTimeRadius.Text)
               , Convert.ToInt16(ChkShift.Checked), Convert.ToInt16(!string.IsNullOrEmpty(Txttime.Text)), numericUpDown2.Value, Convert.ToInt16(Chkotbaseondept.Checked), CmbLatededutionType.Text, TxtLateMinutes.Text);



            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";
                Symbol = 0;
                Element = 0;
                Number = 0;
                TxtWoredHalftimeMin.Text = "0";
                txtPrensentMin.Text = "0";
                FlxPayslipOrder.Rows.Count = 1;
                FlxPayslipOrder.Rows.Count = 2;
                TxtElementCode.Clear();
                TxtOTStartTimeRadius.Clear();
                TxtElementName.Clear();
                TxtElementCode.Enabled = true;
                TxtFormula.Clear();
                FillPaySlip();
                FillListElement();
                CmbType.SelectedIndex = -1;
                CmbProcedure.SelectedIndex = -1;
                Rbnceiling.Checked = false;
                RbnRound.Checked = false;
                RbnFloor.Checked = false;
                TxtElementCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        public void DisplayDtTable()
        {
            DataTable DS = new DataTable();
            DS = BL.SelectRuleEngine("Fill1","");
             int row = DS.Rows.Count;
             if (row > 0)
             {
                 for (int i = 0; i < row; i++)
                 {
                     if (DS.Rows[i]["isNonPaidSundays"].ToString() == "1")
                     {
                         ChkisNonPaid.Checked = true;
                     }
                     else
                     {
                         ChkisNonPaid.Checked = false;
                         TxtNonPaidSunday.Enabled = false;
                     }
                     if (DS.Rows[i]["StartTimeOT"].ToString() == "1")
                     {
                         ChkOt.Checked = true;
                     }
                     else
                     {
                         ChkOt.Checked = false;
                     }
                     if (DS.Rows[i]["ShiftStartTime"].ToString() == "1")
                     {
                         ChkShift.Checked = true;
                     }
                     else
                     {
                         ChkShift.Checked = false;
                     }
                     if (DS.Rows[i]["OTEstAllocBasedonDept"].ToString() == "1")
                     {
                         Chkotbaseondept.Checked = true;
                     }
                     else
                     {
                         Chkotbaseondept.Checked = false;
                     }
                     
                 }
             }
        }
        private void LbElementCode_DoubleClick(object sender, EventArgs e)
        {
           
        }

        private void LbElementCode_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (Element == 0 &&  Number == 0)
            {
                if (LbElementCode.SelectedItem != null)
                {
                    Symbol = 0;
                    Element = 1;
                    string[] words = LbElementCode.SelectedItem.ToString().Split('|');
                    var selectionIndex = TxtFormula.Text.Length;
                    TxtFormula.Text = TxtFormula.Text.Insert(selectionIndex, " " + words[0] + " ");
                    //textBox1.SelectionStart = selectionIndex + insertText.Length;
                    // TxtFormula.Text+=words[0];
                }
            }
        }

        private void FrmRuleEngine_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                Symbol = 0;
                Element = 0;
                Number = 0;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, StrAction);
                BtnSubmit.Text = "&Submit";
                FlxPayslipOrder.Rows.Count = 1;
                FlxPayslipOrder.Rows.Count = 2;
                TxtElementCode.Clear();
                TxtElementName.Clear();
                TxtOTStartTimeRadius.Clear();
                TxtOtRadius.Clear();
                TxtFormula.Clear();
                FillListElement();
                FillPaySlip();
                TxtElementCode.Enabled = true;
                CmbType.SelectedIndex = -1;
                CmbProcedure.SelectedIndex = -1;
                TxtWoredHalftimeMin.Text = "0";
                txtPrensentMin.Text = "0";
                Rbnceiling.Checked = false;
                RbnRound.Checked = false;
                RbnFloor.Checked = false;
                TxtElementCode.Focus();
            }
        }

        private void TxtFormula_KeyPress(object sender, KeyPressEventArgs e)
        {
           string Formula = "1234567890.\b()+-*/";
            if (Formula.Contains(e.KeyChar.ToString()))
            {
                TxtFormula.Text = " ";
            }
            else
            {
                e.Handled = true;
            }
        }

        private void FillGrid()
        {
            FlxSRuleEngine.Rows.Count=1;
            DataTable dt = new DataTable();
            dt = BL.SelectRuleEngine("Fillgrid","");
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    FlxSRuleEngine.Rows.Add();
                    FlxSRuleEngine[i, 1] = dt.Rows[i - 1]["ElementCode"].ToString();
                    FlxSRuleEngine[i, 2] = dt.Rows[i - 1]["Description"].ToString();
                }
                SW.SWRowHeaderNoComp(FlxSRuleEngine);
            }
        }

        private void TblRuleEngine_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TblRuleEngine.SelectedTab.Text == "Edit")
            {
                    FillGrid();
                    TxtSElementCode.Focus();
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
            }
        }

        private void TxtSElementCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("SElement");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RuleEngine");
            FrmV.ShowDialog(this);
        }

        private void TxtSElementCode_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SElement");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RuleEngine");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtSElementCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SElement");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RuleEngine");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSElementCode_TextChanged(object sender, EventArgs e)
        {
            FlxSRuleEngine.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectRuleEngine("FillgridTextChange", TxtSElementCode.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    FlxSRuleEngine.Rows.Add();
                    FlxSRuleEngine[i, 1] = dt.Rows[i - 1]["ElementCode"].ToString();
                    FlxSRuleEngine[i, 2] = dt.Rows[i - 1]["Description"].ToString();
                }
                SW.SWRowHeaderNoComp(FlxSRuleEngine);
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSElementCode.Clear();
            TxtSElementName.Clear();
            FillGrid();
        }

        private void FlxSRuleEngine_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = FlxSRuleEngine.Row;
            int CurrentRow1 = FlxSRuleEngine.MouseRow;
            if (CurrentRow >= 1 && CurrentRow1 > 0)
            {
                if (Convert.ToString(FlxSRuleEngine[CurrentRow, 1]) != "")
                {
                    if (FlxSRuleEngine.ColSel == 3)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TblRuleEngine.SelectedTab = Add;
                        TxtElementCode.Enabled = false;
                        DataTable dt = new DataTable();
                        dt = BL.SelectRuleEngine("FillgridTextChange", Convert.ToString(FlxSRuleEngine[CurrentRow, 1]));
                        if (dt.Rows.Count > 0)
                        {
                            TxtElementCode.Text = Convert.ToString(FlxSRuleEngine[CurrentRow, 1]);
                            TxtElementName.Text = Convert.ToString(FlxSRuleEngine[CurrentRow, 2]);
                            TxtFormula.Text = dt.Rows[0]["Formula"].ToString();
                            CmbType.Text = dt.Rows[0]["RuleType"].ToString();
                            CmbProcedure.Text = dt.Rows[0]["CalProcedure"].ToString();
                            comboBox1.Text = dt.Rows[0]["Applicable"].ToString();
                            ChkRoundOT.Checked = Convert.ToBoolean(dt.Rows[0]["RoundOT"]);
                            RbnRound.Checked = Convert.ToBoolean(dt.Rows[0]["RoundAmount"]);
                            TxtMaxLimit.Text = dt.Rows[0]["MaxLimit"].ToString();
                            Rbnceiling.Checked = Convert.ToBoolean(dt.Rows[0]["isCeiling"]);
                            RbnFloor.Checked = Convert.ToBoolean(dt.Rows[0]["isFloor"]);
                            if (TxtMaxLimit.Text == "")
                            {
                                TxtMaxLimit.Text = "0.00";
                            }
                        }
                        FlxSRuleEngine.Col = 1;

                    }
                    else if (FlxSRuleEngine.ColSel == 4)
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectRuleEngine("Delete", Convert.ToString(FlxSRuleEngine[CurrentRow, 1]));
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            FlxSRuleEngine.Col = 1;
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
                        }
                        FlxSRuleEngine.Col = 1;
                    }
                }
            }
        }

        private void FillPaySlip()
        {
            FlxPayslipOrder.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectRuleEngine("SalaryOrder", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    FlxPayslipOrder.Rows.Add();
                    FlxPayslipOrder[i, 1] = dt.Rows[i - 1]["ElementCode"].ToString();
                    FlxPayslipOrder[i, 2] = dt.Rows[i - 1]["Description"].ToString();
                    FlxPayslipOrder[i, 3] = dt.Rows[i - 1]["ProcessOrder"].ToString();
                    FlxPayslipOrder[i, 4] = Convert.ToInt16(dt.Rows[i - 1]["Actual"]);
                    FlxPayslipOrder[i, 5] = Convert.ToInt16(dt.Rows[i - 1]["SalaryOrder"]);
                    FlxPayslipOrder[i, 6] = Convert.ToInt16(dt.Rows[i - 1]["Editable"]);
                    FlxPayslipOrder[i, 7] = Convert.ToInt16(dt.Rows[i - 1]["Arrear"]);
                }
                SW.SWRowHeaderNoComp(FlxPayslipOrder);
            }
            else
            {
                FlxPayslipOrder.Rows.Count = 2;
            }
            dt.Rows.Clear();
            dt = BL.SelectRuleEngine("SelectCount", "");
            if (dt.Rows.Count > 0)
            {
                NUDLatePeriod.Value = Convert.ToDecimal(dt.Rows[0]["LatePeriod"]);
                NUDLateCount.Value = Convert.ToDecimal(dt.Rows[0]["LateCount"]);
                numericUpDown1.Value = Convert.ToDecimal(dt.Rows[0]["LateGracePeriod"]);
                ChkRoundOT.Checked = Convert.ToBoolean(dt.Rows[0]["RoundOT"]);
                ChkOt.Checked = Convert.ToBoolean(dt.Rows[0]["StartTimeOT"]);
                TxtWoredHalftimeMin.Text = dt.Rows[0]["WorkHalfTime"].ToString();
                txtPrensentMin.Text = dt.Rows[0]["PersentHours"].ToString();
                ChkLeaveOtLunchDudution.Checked = Convert.ToBoolean(dt.Rows[0]["LeaveOtLunchDedution"]);
                TxtMinEligibleCo.Text = dt.Rows[0]["MinimumEligibleCo"].ToString();
                TxtNonPaidSunday.Text = dt.Rows[0]["NonPaidSundays"].ToString();
                TxtOtRadius.Text = dt.Rows[0]["OtStartTime"].ToString();
                StartDate = Convert.ToInt16(dt.Rows[0]["StartDate"]);
                ChkisNonPaid.Checked = Convert.ToBoolean(dt.Rows[0]["isNonPaidSundays"]);
                ChkAttendanceBonus.Checked = Convert.ToBoolean(dt.Rows[0]["AttBonusLateMinute"]);

                CmbLateType.Text = dt.Rows[0]["LateCalculationType"].ToString();
                TxtPermissionDay.Text = dt.Rows[0]["MaxPerDay"].ToString();
                TxtDeductionMin.Text = dt.Rows[0]["DedutionMinutes"].ToString();
                TxtMaxPerMin.Text = dt.Rows[0]["MaxPerMinutes"].ToString();
                TxtMaxPerSingleMin.Text = dt.Rows[0]["MaxPerSinglePer"].ToString();
                TxtOTStartTimeRadius.Text = dt.Rows[0]["OtStartTimeRadius"].ToString();
                ChkShift.Checked = Convert.ToBoolean(dt.Rows[0]["ShiftStartTime"]);
                Txttime.Text = dt.Rows[0]["AttendanceBonusTime"].ToString();
                if (dt.Rows[0]["AttendanceBonusAmount"] != "" || dt.Rows[0]["AttendanceBonusAmount"] != null)
                {
                    numericUpDown2.Value = Convert.ToDecimal(dt.Rows[0]["AttendanceBonusAmount"]);
                }
                else
                {
                    numericUpDown2.Value = 0;
                }
                Chkotbaseondept.Checked = Convert.ToBoolean(dt.Rows[0]["OTEstAllocBasedonDept"]);
                if (dt.Rows[0]["LateFreeMinutes"].ToString() == "")
                {
                    TxtLateMinutes.Value = 0;
                }
                else
                {
                    TxtLateMinutes.Value = Convert.ToDecimal(dt.Rows[0]["LateFreeMinutes"]);
                }
                CmbLatededutionType.Text = dt.Rows[0]["LateDedutionType"].ToString();
            }
            if (TxtNonPaidSunday.Text == "")
            {
                TxtNonPaidSunday.Text = "0";
            }
            if (TxtMinEligibleCo.Text == "")
            {
                TxtMinEligibleCo.Text = "0";
            }
            if (TxtMaxLimit.Text == "")
            {
                TxtMaxLimit.Text = "0.00";
            }
        }

        private void TxtElementCode_Validated(object sender, EventArgs e)
        {
            if (TxtElementCode.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatData("RuleEngineHd", "ElementCode", TxtElementCode.Text) == false)
                    {
                        TxtElementCode.Clear();
                        TxtElementName.Clear();
                        TxtElementCode.Focus();
                    }
                }
            }
        }

        private void TxtFormula_Enter(object sender, EventArgs e)
        {
            TxtFormula.SelectionStart = TxtFormula.Text.Length;
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void Btn1_Click(object sender, EventArgs e)
        {
            if (Element == 0)
            {
                Symbol = 0;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + "1";
            }
        }

        private void Btn2_Click(object sender, EventArgs e)
        {
            if (Element == 0)
            {
                Symbol = 0;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + "2";
            }
        }

        private void Btn3_Click(object sender, EventArgs e)
        {
            if (Element == 0)
            {
                Symbol = 0;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + "3";
            }
        }

        private void Btn4_Click(object sender, EventArgs e)
        {
            if (Element == 0)
            {
                Symbol = 0;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + "4";
            }
        }

        private void Btn5_Click(object sender, EventArgs e)
        {
            if (Element == 0)
            {
                Symbol = 0;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + "5";
            }
        }

        private void Btn6_Click(object sender, EventArgs e)
        {
            if (Element == 0)
            {
                Symbol = 0;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + "6";
            }
        }

        private void Btn7_Click(object sender, EventArgs e)
        {
            if (Element == 0)
            {
                Symbol = 0;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + "7";
            }
        }

        private void Btn8_Click(object sender, EventArgs e)
        {
            if (Element == 0)
            {
                Symbol = 0;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + "8";
            }
        }

        private void Btn9_Click(object sender, EventArgs e)
        {
            if (Element == 0)
            {
                Symbol = 0;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + "9";
            }
        }

        private void Btn10_Click(object sender, EventArgs e)
        {
            if (Element == 0)
            {
                Symbol = 0;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + "0";
            }
        }

        private void Btndot_Click(object sender, EventArgs e)
        {
            if (Symbol == 0 && Element==0)
            {
                Symbol = 1;
                Number = 1;
                TxtFormula.Text = TxtFormula.Text + ".";
            }
        }

        private void BtnPlus_Click(object sender, EventArgs e)
        {
            if (Symbol == 0)
            {
                Symbol = 1;
                Element = 0;
                Number = 0;
                TxtFormula.Text = TxtFormula.Text + " + ";
            }
        }

        private void BtnMinus_Click(object sender, EventArgs e)
        {
            if (Symbol == 0)
            {
                Symbol = 1;
                Element = 0;
                Number = 0;
                TxtFormula.Text = TxtFormula.Text + " - ";
            }
        }

        private void BtnStar_Click(object sender, EventArgs e)
        {
            if (Symbol == 0)
            {
                Symbol = 1;
                Element = 0;
                Number = 0;
                TxtFormula.Text = TxtFormula.Text + " * ";
            }
        }

        private void BtnDiv_Click(object sender, EventArgs e)
        {
            if (Symbol == 0)
            {
                Symbol = 1;
                Element = 0;
                Number = 0;
                TxtFormula.Text = TxtFormula.Text + " / ";
            }
        }

        private void Btnrightcur_Click(object sender, EventArgs e)
        {
            TxtFormula.Text = TxtFormula.Text + " ( ";
            Symbol = 1;
            Element = 0;
            Number = 0;
        }

        private void BtnLeftcur_Click(object sender, EventArgs e)
        {
            TxtFormula.Text = TxtFormula.Text + " ) ";
            Symbol = 0;
            Element = 1;
            Number = 1;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Symbol = 0;
            Element = 0;
            Number = 0;
            TxtFormula.Clear();
        }

        private void TxtWoredHalftimeMin_Validated(object sender, EventArgs e)
        {
            if (TxtWoredHalftimeMin.Text == "")
            {
                TxtWoredHalftimeMin.Text = "0";
            }
        }

        private void TxtWoredHalftimeMin_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                  && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                  && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                  && e.KeyChar != '9' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void TxtWoredHalftimeMin_TextChanged(object sender, EventArgs e)
        {
            if (TxtWoredHalftimeMin.Text != "")
            {
                int hours = (Convert.ToInt16(TxtWoredHalftimeMin.Text) - Convert.ToInt16(TxtWoredHalftimeMin.Text) % 60) / 60;
                TxtWoredHalftime.Text = "" + hours + ":" + (Convert.ToInt16(TxtWoredHalftimeMin.Text) - hours * 60);
            }
        }

        private void txtPrensentMin_Validated(object sender, EventArgs e)
        {
            if (txtPrensentMin.Text == "")
            {
                txtPrensentMin.Text = "0";
            }
        }

        private void txtPrensentMin_TextChanged(object sender, EventArgs e)
        {
            if (txtPrensentMin.Text != "")
            {
                int hours = (Convert.ToInt16(txtPrensentMin.Text) - Convert.ToInt16(txtPrensentMin.Text) % 60) / 60;
                TxtPresentHours.Text = "" + hours + ":" + (Convert.ToInt16(txtPrensentMin.Text) - hours * 60);
            }
        }

        private void txtPrensentMin_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                  && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                  && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                  && e.KeyChar != '9' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void TxtMinEligibleCo_TextChanged(object sender, EventArgs e)
        {
            if (TxtMinEligibleCo.Text != "")
            {
                int hours = (Convert.ToInt16(TxtMinEligibleCo.Text) - Convert.ToInt16(TxtMinEligibleCo.Text) % 60) / 60;
                TxtMinEligibleHours.Text = "" + hours + ":" + (Convert.ToInt16(TxtMinEligibleCo.Text) - hours * 60);
            }
        }

        private void TxtMinEligibleCo_Validated(object sender, EventArgs e)
        {
            if (TxtMinEligibleCo.Text == "")
            {
                TxtMinEligibleCo.Text = "0";
            }
        }

        private void TxtMinEligibleCo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                  && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                  && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                  && e.KeyChar != '9' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void ChkOt_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkOt.Checked == true)
            {
                TxtOtRadius.Enabled = false;
                TxtOtRadius.Text = "0";
            }
            else
            {
                TxtOtRadius.Enabled = true;
            }
        }

        private void ChkisNonPaid_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkisNonPaid.Checked == true)
            {
                TxtNonPaidSunday.Enabled = true;
            }
            else
            {
                TxtNonPaidSunday.Enabled = false;
                TxtNonPaidSunday.Text = "0";
            }
        }

        private void TxtMaxLimit_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtMaxLimit.Text, e);
        }

        private void tabPage2_Click(object sender, EventArgs e)
        {
            
        }

        private void TxtDeductionMin_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                  && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                  && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                  && e.KeyChar != '9' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void TxtDeductionMin_TextChanged(object sender, EventArgs e)
        {
            if (TxtDeductionMin.Text != "")
            {
                int hours = (Convert.ToInt16(TxtDeductionMin.Text) - Convert.ToInt16(TxtDeductionMin.Text) % 60) / 60;
                TxtDeductionHours.Text = "" + hours + ":" + (Convert.ToInt16(TxtDeductionMin.Text) - hours * 60);
            }
        }

        private void TxtDeductionMin_Validated(object sender, EventArgs e)
        {
            if (TxtDeductionMin.Text == "")
            {
                TxtDeductionMin.Text = "0";
            }
        }

        private void CmbLateType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbLateType.Text == "Actual")
            {
                TxtDeductionMin.Enabled = false;
                TxtDeductionHours.Enabled = false;
            }
            else
            {
                TxtDeductionMin.Enabled = true;
                TxtDeductionHours.Enabled = true;
            }
        }

        private void TxtPermissionDay_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                  && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                  && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                  && e.KeyChar != '9' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void TxtMaxPerMin_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                  && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                  && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                  && e.KeyChar != '9' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void TxtMaxPerMin_TextChanged(object sender, EventArgs e)
        {
            if (TxtMaxPerMin.Text != "")
            {
                int hours = (Convert.ToInt16(TxtMaxPerMin.Text) - Convert.ToInt16(TxtMaxPerMin.Text) % 60) / 60;
                TxtMaxPerHours.Text = "" + hours + ":" + (Convert.ToInt16(TxtMaxPerMin.Text) - hours * 60);
            }
        }

        private void TxtMaxPerMin_Validated(object sender, EventArgs e)
        {
            if (TxtMaxPerMin.Text == "")
            {
                TxtMaxPerMin.Text = "0";
            }
        }

        private void TxtMaxPerSingleMin_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                  && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                  && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                  && e.KeyChar != '9' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void TxtMaxPerSingleMin_TextChanged(object sender, EventArgs e)
        {
            if (TxtMaxPerSingleMin.Text != "")
            {
                int hours = (Convert.ToInt16(TxtMaxPerSingleMin.Text) - Convert.ToInt16(TxtMaxPerSingleMin.Text) % 60) / 60;
                TxtMaxPerSingleHours.Text = "" + hours + ":" + (Convert.ToInt16(TxtMaxPerSingleMin.Text) - hours * 60);
            }
        }

        private void TxtMaxPerSingleMin_Validated(object sender, EventArgs e)
        {
            if (TxtMaxPerSingleMin.Text == "")
            {
                TxtMaxPerSingleMin.Text = "0";
            }
        }

        private void FlxSRuleEngine_Click(object sender, EventArgs e)
        {

        }

        private void FlxPayslipOrder_Click(object sender, EventArgs e)
        {

        }

        private void TxtOTStartTimeRadius_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                 && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                 && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                 && e.KeyChar != '9' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void TxtOtRadius_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                 && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                 && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                 && e.KeyChar != '9' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void groupBox5_Enter(object sender, EventArgs e)
        {

        }

        private void Txttime_Validated(object sender, EventArgs e)
        {
            if (Txttime.Text == "")
            {
                Txttime.Text = "0";
            }
        }

        private void numericUpDown2_Validated(object sender, EventArgs e)
        {
           
        }

        private void Txttime_Validated_1(object sender, EventArgs e)
        {
            if (Txttime.Text != "" || Txttime.Text != null)
            {
                if (Convert.ToDouble(Txttime.Text) > 5)
                {
                    MessageBox.Show("Only 5 minutes allowed");
                    return;
                }
            }
        }

        private void CmbLatededutionType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbLatededutionType.Text == "Based on count")
            {
                TxtLateMinutes.Enabled = false;
                TxtLateMinutes.Value = 0;
                NUDLateCount.Enabled = true;
            }
            else if (CmbLatededutionType.Text == "Based on minutes")
            {
                NUDLateCount.Value=0;
                NUDLateCount.Enabled=false;
                TxtLateMinutes.Enabled = true;
            }
        }
    }
}
