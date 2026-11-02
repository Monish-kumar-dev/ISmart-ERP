using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;
using C1.Win.FlagFiles;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using System.IO;
using Microsoft.VisualBasic;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmTrainingParticipants : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmTrainingParticipants()
        {
            InitializeComponent();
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
                DateTime StartDate = Convert.ToDateTime(TxtTrainingStartDate.Text);
                DateTime EndDate = Convert.ToDateTime(TxtTrainingEndDate.Text);
                Double TotalDays = (EndDate - StartDate).TotalDays + 1;
                if (TotalDays < Convert.ToDouble(TxtDuration.Text))
                {
                    MessageBox.Show("The StartDate and EndDate does not matched training Duration Days");
                    TxtTrainingEndDate.Focus();
                    return;
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(Flxtraining))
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
                MessageBox.Show(ex.Message.ToString());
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
        private void InsertTable(String FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
            DtData.Columns.Add(new DataColumn("DOJ", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < Flxtraining.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                DRow["EmployeeCode"] = Convert.ToString(Flxtraining[i + 1, 1]);
                DRow["EmployeeName"] = Convert.ToString(Flxtraining[i + 1, 2]);
                DRow["DOJ"] = Convert.ToString(Flxtraining[i + 1, 3]);
                DRow["SlNo"] = Convert.ToInt64(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.InsertParticipants(TxtEntryNo.Text + "/" + TxtAccyear.Text, DTPEnt.Text, TxtAccyear.Text, _intIncNo.ToString(), TxtPrgmName.Text, TxtPlanDate.Text, TxtTrainingStartDate.Text, DtAllocate, MdlAuto.StrUserName, FlagType,TxtTrainingEndDate.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                Flxtraining.Rows.Count = 1;
                Flxtraining.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Training Participants");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FlxParticipants.Rows.Count = 1;
            Filldt = BL.selectParticipants("Fill", "", "",DTP1.Text,DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["ProgramName"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxParticipants);
        }
        private void CodeGen()       
        {
            try 
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_TrainingParticipantsHD", "IncNo", "1", "1", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    TxtEntryNo.Text = "BH"+ Convert.ToString(String.Format("{0:D1}", _intIncNo));
                    DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    TxtAccyear.Text = Convert.ToString(SW.STGenAccYear());
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "PendingPrograms":
                        SW.SWComSearch("TrainingCallSearch", "PendingPrograms", "PendingPrograms", "", "", "", "", "", "", "", "","");
                        break;
                    case "Participants":
                        SW.SWComSearch("TrainingCallSearch", "Participants", "Participants", "", "", "", "", "", "", "", "", "");
                        break;
                    case "ProgramEntry":
                        SW.SWComSearch("TrainingCallSearch", "ProgramEntry", "ProgramEntry", "", "", "", "", "", "", "", "", "");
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
                    case "PendingPrograms":
                        TxtPrgmName.Text = FrmViewNew.listvar;
                        TxtPlanDate.Text = FrmViewNew.ListSubVar;
                        DataTable dt = new DataTable();
                        dt = BL.selectParticipants("ProgramDetails",FrmViewNew.listvar, "",DTP1.Text,DTP2.Text);
                        if (dt.Rows.Count > 0)
                        {
                            TxtTrainingLoc.Text = Convert.ToString(dt.Rows[0]["Training"]);
                            TxtDuration.Text = Convert.ToString(dt.Rows[0]["ProgramDurationDays"]);
                            TxtTrainingStartDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            TxtBatch.Text = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                            TxtProgramDescription.Text = Convert.ToString(dt.Rows[0]["ProgramDescription"]);
                        }
                        break;
                    case "Participants":
                        int RowCount = Flxtraining.Rows.Count;
                        RowCount = Flxtraining.Rows.Count;
                        if ((Flxtraining.Row + 1) == RowCount)
                        {
                            if (SW.SWFlexGridCheckReapted(Flxtraining, FrmViewNew.listvar, 1))
                            {
                                RowCount = Flxtraining.Rows.Count;
                                Flxtraining[RowCount - 1, 1] = FrmViewNew.listvar;
                                Flxtraining[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                                Flxtraining[RowCount - 1, 3] = Convert.ToDateTime(FrmViewNew.ListSubVar1).ToString("dd/MM/yyyy");
                                Flxtraining.Select(RowCount - 1, 3, true);
                            }
                            else
                            {
                                MessageBox.Show("This Employee Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            int selectedRow = Flxtraining.Row;
                            if (SW.SWFlexGridCheckReapted(Flxtraining, FrmViewNew.listvar, 1))
                            {
                                Flxtraining[selectedRow, 1] = FrmViewNew.listvar;
                                Flxtraining[selectedRow, 2] = FrmViewNew.ListSubVar;
                                Flxtraining[selectedRow, 3] = Convert.ToDateTime(FrmViewNew.ListSubVar1).ToString("dd/MM/yyyy");
                                Flxtraining.Select(selectedRow, 3, true);
                            }
                            else
                            {
                                MessageBox.Show("This Employee Already Exists", SW.strCompanyName);
                            }
                        }
                        SW.SWRowHeaderNocomp(Flxtraining);
                        break;
                    case "ProgramEntry":
                        TxtSEntryNo.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTrainingParticipants_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Training Participants");
            CodeGen();
            
        }

        private void TxtPrgmName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PendingPrograms");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingParticipants");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtPrgmName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PendingPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingParticipants");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtPrgmName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PendingPrograms");
                           SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingParticipants");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtPrgmName_Enter(object sender, EventArgs e)
        {
            LblHlp.Visible = true;
        }

        private void TxtPrgmName_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
        }

        private void Flxtraining_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (Flxtraining.RowSel >= 1)
                {
                    if (Flxtraining.MouseRow > 0)
                    {
                        if (Flxtraining.ColSel == 1)
                        {
                            Callsearch("Participants");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingParticipants");
                            FrmV.Show(this);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LblInsRow_Click(object sender, EventArgs e)
        {

        }

        private void Flxtraining_EnterCell(object sender, EventArgs e)
        {
            if (Flxtraining.ColSel == 1)
            {
                LblHelp1.Visible = true;
            }
            if (Flxtraining.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;
            }
            LblInsRow.Visible = true;
        }

        private void Flxtraining_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (Flxtraining.RowSel >= 1)
            //    {
            //        if (Flxtraining.ColSel == 1)
            //        {
            //            Callsearch("Participants");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingParticipants");
            //            FrmV.Show(this);
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void Flxtraining_LeaveCell(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
            LblInsRow.Visible = false;
            LblDelRow.Visible = false;
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ProgramEntry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingParticipants");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ProgramEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingParticipants");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ProgramEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingParticipants");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            LblSHlp.Visible = true;
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            LblSHlp.Visible = false;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Training", "Training Participants");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    Flxtraining.Rows.Count = 1;
                    Flxtraining.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    SW.SWRowHeaderNocomp(Flxtraining);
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

        private void TbControl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbControl.SelectedTab.Text == "Edit")
                {
                    FlxParticipants.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        FlxParticipants.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                    }
                    CodeGen();
                }
                SW.SWRowHeaderNoComp(FlxParticipants);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void Flxtraining_KeyDownEdit(object sender, C1.Win.C1FlexGrid.KeyEditEventArgs e)
        {

        }

        private void Flxtraining_KeyDown(object sender, KeyEventArgs e)
        {
            if (Flxtraining.RowSel >= 1)
            {
                if (Flxtraining.MouseRow > 0)
                {
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                    }
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Participants");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingParticipants");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                    if (e.KeyCode == Keys.F2)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            int selectedRow = Flxtraining.Row;
                            if (Flxtraining.Rows.Count > 1)
                            {
                                SW.C1RowDeleteNew(Flxtraining);
                                SW.SWRowHeaderNocomp(Flxtraining);
                            }
                        }
                    }
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = Flxtraining.RowSel;
                        int Col = Flxtraining.ColSel;
                        Flxtraining.Clear(ClearFlags.Content, Row, Col);
                    }
                    else if (e.KeyCode == Keys.F3)
                    {
                        SW.C1RowInsert(Flxtraining);
                        SW.SWRowHeaderNocomp(Flxtraining);
                    }
                    else if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWFlexLastColRowGen(Flxtraining, Flxtraining.Cols.Count, 13);
                    }
                }
                SW.SWRowHeaderNocomp(Flxtraining);
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtSEntryNo.Clear();
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            TxtSEntryNo.Clear();
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            FillGrid();
        }
        public void DisplayHeaderTable(String FlagType, String ProgramName)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectParticipants("SelectHd", ProgramName, "", DTP1.Text, DTP2.Text);
                if (DS.Rows.Count > 0)
                {
                    DTPEnt.Text = Convert.ToDateTime(DS.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                    TxtPrgmName.Text = Convert.ToString(DS.Rows[0]["ProgramName"]);
                    TxtPlanDate.Text = Convert.ToDateTime(DS.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                    TxtAccyear.Text = Convert.ToString(DS.Rows[0]["AccountYear"]);

                    TxtTrainingLoc.Text = Convert.ToString(DS.Rows[0]["Training"]);
                    TxtTrainingStartDate.Text = Convert.ToDateTime(DS.Rows[0]["ProgramStartDate"]).ToString("dd/MM/yyyy");
                    TxtDuration.Text = Convert.ToString(DS.Rows[0]["ProgramDurationDays"]);
                    TxtBatch.Text = TxtEntryNo.Text + "/" + Convert.ToString(DS.Rows[0]["AccountYear"]);
                    TxtProgramDescription.Text = Convert.ToString(DS.Rows[0]["ProgramDescription"]);
                    if (Convert.ToString(DS.Rows[0]["TrainingEndDate"]) != "")
                    {
                        TxtTrainingEndDate.Text = Convert.ToDateTime(DS.Rows[0]["TrainingEndDate"]).ToString("dd/MM/yyyy");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String FlagType, String ProgramName)
        {

            DataTable DT = new DataTable();
            Flxtraining.Rows.Count = 1;
            DT = BL.selectParticipants("SelectDt", ProgramName, "", DTP1.Text, DTP2.Text);
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                Flxtraining.Rows.Add();
                Flxtraining[Flxtraining.Rows.Count - 1, 1] = Convert.ToString(DT.Rows[i]["EmployeeCode"]);
                Flxtraining[Flxtraining.Rows.Count - 1, 2] = Convert.ToString(DT.Rows[i]["EmployeeName"]);
                Flxtraining[Flxtraining.Rows.Count - 1, 3] = Convert.ToDateTime(DT.Rows[i]["DOJ"]).ToString("dd/MM/yyyy");
            }
            SW.SWRowHeaderNocomp(Flxtraining);
        }

        private void FlxParticipants_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FlxParticipants.Row;
                if (FlxParticipants.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlxParticipants[selectedRow, 1]) != "")
                        {
                            if (FlxParticipants.ColSel == 4)
                            {

                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlxParticipants[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0];
                                DisplayHeaderTable("SelectHd", Convert.ToString(FlxParticipants[selectedRow, 1]));
                                DisplayDtTable("SelectDt", Convert.ToString(FlxParticipants[selectedRow, 1]));
                                TbControl.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Training", "Training Participants");
                            }
                            else if (FlxParticipants.ColSel == 5)
                            {
                                StrAction = "Delete";
                                if (SW.ChkReverseData("This Entry", "Tbl_TrainingAttendanceHD", "BatchNo", Convert.ToString(FlxParticipants[selectedRow, 1]), "", "", "Training Attendance"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteParticipants("Delete", Convert.ToString(FlxParticipants[selectedRow, 1]), "", DTP1.Text, DTP2.Text);
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        FlxParticipants.Rows.Count = 1;
                                        FlxParticipants.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        SW.SetFunctionalrights("Training", "Training Participants");
                                        FillGrid();
                                    }
                                }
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

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            FlxParticipants.Rows.Count = 1;
            Filldt = BL.selectParticipants("Get", "", TxtSEntryNo.Text, DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["ProgramName"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxParticipants);
        }

        private void TxtTrainingEndDate_Leave(object sender, EventArgs e)
        {
            DateTime StartDate =Convert.ToDateTime(TxtTrainingStartDate.Text);
            DateTime EndDate = Convert.ToDateTime(TxtTrainingEndDate.Text);
            Double TotalDays = (EndDate - StartDate).TotalDays+1;
            if (TotalDays < Convert.ToDouble(TxtDuration.Text))
            {
                MessageBox.Show("The StartDate and EndDate does not matched training Duration Days");
                TxtTrainingEndDate.Focus();
                return;
            }
        }

        private void TxtTrainingEndDate_Validated(object sender, EventArgs e)
        {
           
        }

        private void TxtTrainingEndDate_Leave_1(object sender, EventArgs e)
        {
            DateTime StartDate = Convert.ToDateTime(TxtTrainingStartDate.Text);
            DateTime EndDate = Convert.ToDateTime(TxtTrainingEndDate.Text);
            Double TotalDays = (EndDate - StartDate).TotalDays+1;
            if (TotalDays < Convert.ToDouble(TxtDuration.Text))
            {
                MessageBox.Show("The StartDate and EndDate does not matched training Duration Days");
                TxtTrainingEndDate.Focus();
                return;
            }
        }

        private void TxtTrainingEndDate_Validated_1(object sender, EventArgs e)
        {

        }

        private void TxtTrainingStartDate_Leave(object sender, EventArgs e)
        {

        }

        private void DTPTrainDate_Validated(object sender, EventArgs e)
        {
            if (TxtTrainingStartDate.Text != "")
            {
                if (TxtTrainingEndDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTrainingEndDate.Text), Convert.ToDateTime(TxtTrainingStartDate.Text), "To Date") == false)
                    {
                        TxtTrainingStartDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }
        }

        private void DTPTrainDate_ValueChanged(object sender, EventArgs e)
        {
            if (DTPTrainDate.Text != "")
            {
                TxtTrainingStartDate.Text = Convert.ToDateTime(DTPTrainDate.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DtpEndDate_Validated(object sender, EventArgs e)
        {
            if (TxtTrainingEndDate.Text != "")
            {
                if (TxtTrainingStartDate.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtTrainingStartDate.Text), Convert.ToDateTime(TxtTrainingEndDate.Text), "From Date") == false)
                    {
                        TxtTrainingEndDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTrainingEndDate.Text).ToString("dd/MM/yyyy")) == false)
                        {
                            TxtTrainingEndDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }

        private void DtpEndDate_ValueChanged(object sender, EventArgs e)
        {
            if (DtpEndDate.Text != "")
            {
                TxtTrainingEndDate.Text = Convert.ToDateTime(DtpEndDate.Text).ToString("dd/MM/yyyy");
            }
        }
    }
}
