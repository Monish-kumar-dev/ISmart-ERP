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
    public partial class FrmTrainingAttendance : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        String batch = "", Program = "";
        public FrmTrainingAttendance(String BatchNo="",String ProgramName="")
        {
            InitializeComponent();
            batch = BatchNo;
            Program = ProgramName;
            
        }
        private void FrmTrainingAttendance_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Training Attendance");
            CodeGen();
            SW.SWRowHeaderNocomp(FlxAttendance);

            DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            String EntryNo = SW.SWGet_NameTwo("EntryNo", "Tbl_TrainingAttendanceHD", "Topic", Program, "BatchNo", batch);
            DisplayHeaderTable("", EntryNo);
            DisplayDtTable("", EntryNo);
            if (MdlAuto.Attendance == 0)
            {
                FlxAttendance.Cols[3].AllowEditing = false;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
            }
            else if (MdlAuto.Attendance == 1)
            {
                FlxAttendance.Cols[3].AllowEditing = true;
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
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
                    if (SW.SWFlxGridValidate(FlxAttendance))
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
            DtData.Columns.Add(new DataColumn("ParticipantCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ParticipantName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Participant", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < FlxAttendance.Rows.Count - 1; i++)
            {
                if (Convert.ToInt64(FlxAttendance[i + 1, 3]) == 1)
                {
                    DRow = DtData.NewRow();
                    DRow["EntryNo"] = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                    DRow["ParticipantCode"] = Convert.ToString(FlxAttendance[i + 1, 1]);
                    DRow["ParticipantName"] = Convert.ToString(FlxAttendance[i + 1, 2]);
                    DRow["Participant"] = Convert.ToInt64(FlxAttendance[i + 1, 3]);
                    DRow["SlNo"] = Convert.ToInt64(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            DtInsert = BL.InsertTrainingAttendance(TxtEntryNo.Text + "/" + TxtAccyear.Text, DTPEnt.Text, TxtAccyear.Text, _intIncNo.ToString(),
               TxtTopic.Text, TxtVenue.Text, TxtFaculty.Text, DtAllocate, MdlAuto.StrUserName, FlagType, DTP.Text, TxtTime.Text, TxtBatchNo.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlxAttendance.Rows.Count = 1;
                FlxAttendance.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Training Attendance");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();

                DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
                {
                    DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FlxsAttendance.Rows.Count = 1;
            Filldt = BL.selectTrainingAttendance("Fill", "", "",DTP1.Text,DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxsAttendance.Rows.Add();
                    FlxsAttendance[FlxsAttendance.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxsAttendance[FlxsAttendance.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxsAttendance[FlxsAttendance.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["Topic"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxsAttendance);  
        }
        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_TrainingAttendanceHD", "IncNo", "1", "1", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                  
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
                    case "Topic":
                        SW.SWComSearch("TrainingCallSearch", "Topic", "Topic", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Faculty":
                        SW.SWComSearch("TrainingCallSearch", "Faculty", "Faculty", "", "", "", "", "", "", "", "", "");
                        break;
                    case "AttendanceEntry":
                        SW.SWComSearch("TrainingCallSearch", "AttendanceEntry", "AttendanceEntry", "", "", "", "", "", "", "", "", "");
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
                    case "Topic":
                        TxtTopic.Text = FrmViewNew.listvar;
                        TxtVenue.Text = FrmViewNew.ListSubVar1;
                        TxtBatchNo.Text = FrmViewNew.ListSubVar2;
                      
                        SW.SWRowHeaderNocomp(FlxAttendance);
                        break;
                    case "Faculty":
                        TxtFacultycode.Text = FrmViewNew.listvar;
                        TxtFaculty.Text = FrmViewNew.ListSubVar;
                        break;
                    case "AttendanceEntry":
                        TxtSEntryNo.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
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
                    SW.SetFunctionalrights("Training", "Training Attendance");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlxAttendance.Rows.Count = 1;
                    FlxAttendance.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    SW.SWRowHeaderNocomp(FlxAttendance);
                    DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        private void TxtTopic_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Topic");
                 SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingAttendance");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTopic_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Topic");
                     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingAttendance");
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

        private void TxtTopic_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Topic");
                     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingAttendance");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtTopic_Enter(object sender, EventArgs e)
        {
            LblHlp.Visible = true;
        }

        private void TxtTopic_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
        }

        private void TxtFaculty_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Faculty");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingAttendance");
            //    FrmV.Show(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtFaculty_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("Faculty");
            //         SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingAttendance");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtFaculty_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Faculty");
            //         SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingAttendance");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}

        }

        private void TxtFaculty_Enter(object sender, EventArgs e)
        {
            //label8.Visible = true;
        }

        private void TxtFaculty_Leave(object sender, EventArgs e)
        {
            //label8.Visible = false;

        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AttendanceEntry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingAttendance");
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
                    Callsearch("AttendanceEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingAttendance");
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
                    Callsearch("AttendanceEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingAttendance");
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

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            
        }
        public void DisplayHeaderTable(String FlagType, String ProgramName)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectTrainingAttendance("SelectHd", "", ProgramName, DTP1.Text, DTP2.Text);
                if (DS.Rows.Count > 0)
                {
                    DTPEnt.Text = Convert.ToDateTime(DS.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                    TxtTopic.Text = Convert.ToString(DS.Rows[0]["Topic"]);
                    TxtVenue.Text = Convert.ToString(DS.Rows[0]["Venue"]);
                    TxtAccyear.Text = Convert.ToString(DS.Rows[0]["AccountYear"]);
                    TxtFaculty.Text = Convert.ToString(DS.Rows[0]["Faculty"]);
                    DTP.Text = Convert.ToDateTime(DS.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                    //TxtFacultycode.Text = Convert.ToString(DS.Rows[0]["Faculty"]);
                    TxtTime.Text = Convert.ToString(DS.Rows[0]["ProgramDurationDays"]);
                    TxtBatchNo.Text = Convert.ToString(DS.Rows[0]["BatchNo"]);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String FlagType, String ProgramName)
        {
            C1.Win.C1FlexGrid.CellStyle CustomStyle = FlxAttendance.Styles.Add("CustomStyle1");
            CustomStyle.BackColor = Color.Red;
            DataTable DT = new DataTable();
            FlxAttendance.Rows.Count = 1;
            DT = BL.selectTrainingAttendance("SelectDt", TxtTopic.Text, ProgramName, DTP1.Text, DTP2.Text);
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlxAttendance.Rows.Add();
                FlxAttendance[FlxAttendance.Rows.Count - 1, 1] = Convert.ToString(DT.Rows[i]["ParticipantCode"]);
                FlxAttendance[FlxAttendance.Rows.Count - 1, 2] = Convert.ToString(DT.Rows[i]["ParticipantName"]);
                FlxAttendance[FlxAttendance.Rows.Count - 1, 3] = Convert.ToBoolean(DT.Rows[i]["Participant"]);
                if (Convert.ToInt32(DT.Rows[i]["Participant"]) == 0)
                {
                    FlxAttendance.SetCellStyle(FlxAttendance.Rows.Count - 1, 3, CustomStyle);
                }  
            }
            SW.SWRowHeaderNocomp(FlxAttendance);
        }

        private void FlxsAttendance_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FlxsAttendance.Row;
                if (FlxsAttendance.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlxsAttendance[selectedRow, 1]) != "")
                        {
                            if (FlxsAttendance.ColSel == 4)
                            {

                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlxsAttendance[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0];
                                TxtAccyear.Text = sps[1];
                                DisplayHeaderTable("SelectHd", Convert.ToString(FlxsAttendance[selectedRow, 1]));
                                DisplayDtTable("SelectDt", Convert.ToString(FlxsAttendance[selectedRow, 1]));
                                tabControl1.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Training", "Training Attendance");
                            }
                            else if (FlxsAttendance.ColSel == 5)
                            {
                                StrAction = "Delete";
                                String BatchNo = SW.SWGet_Name("BatchNo", "Tbl_trainingAttendancehd", "EntryNo", Convert.ToString(FlxsAttendance[selectedRow, 1]));
                                if (SW.ChkReverseData("This Entry", "Tbl_TrainingEvaluationHd", "BatchNo", BatchNo, "", "", "Training Evaluation"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteTrainingAttendance("Delete", Convert.ToString(FlxsAttendance[selectedRow, 1]), "", DTP1.Text, DTP2.Text);
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        FlxsAttendance.Rows.Count = 1;
                                        FlxsAttendance.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        SW.SetFunctionalrights("Training", "Training Attendance");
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    FlxsAttendance.Rows.Count = 1;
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
                        FlxsAttendance.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();

                    }
                }
                SW.SWRowHeaderNoComp(FlxsAttendance);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbEdit_Click(object sender, EventArgs e)
        {

        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            FlxsAttendance.Rows.Count = 1;
            Filldt = BL.selectTrainingAttendance("Get", "", TxtSEntryNo.Text, DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxsAttendance.Rows.Add();
                    FlxsAttendance[FlxsAttendance.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxsAttendance[FlxsAttendance.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxsAttendance[FlxsAttendance.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["Topic"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxsAttendance);
        }

        private void button2_Click(object sender, EventArgs e)
        {
            FlxAttendance.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.selectTrainingAttendance("ParticipantDetails", TxtBatchNo.Text, "", DTP.Text, DTP2.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    C1.Win.C1FlexGrid.CellStyle CustomStyle = FlxAttendance.Styles.Add("CustomStyle");
                    CustomStyle.BackColor = Color.Red;  

                    FlxAttendance.Rows.Add();
                    FlxAttendance[FlxAttendance.Rows.Count - 1, 1] = Convert.ToString(dt.Rows[i]["EmployeeCode"]);
                    FlxAttendance[FlxAttendance.Rows.Count - 1, 2] = Convert.ToString(dt.Rows[i]["EmployeeName"]);
                    FlxAttendance[FlxAttendance.Rows.Count - 1, 3] = Convert.ToInt32(dt.Rows[i]["select"]);
                    if (Convert.ToInt32(dt.Rows[i]["select"]) == 0)
                    {
                        FlxAttendance.SetCellStyle(FlxAttendance.Rows.Count - 1, 3, CustomStyle);
                    }   
                }
               
            }
            SW.SWRowHeaderNocomp(FlxAttendance);
        }
    }
}
