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
    public partial class FrmTrainingExamEnrollment : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmTrainingExamEnrollment()
        {
            InitializeComponent();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

        }
        private void Process()
        {
            FlxEmployeeLevel.Rows = 1;
            FlxEmployeeLevel.Cols = 2;
            FlxEmployeeLevel.FixedCols = 2;
            FlxEmployeeLevel.FrozenCols = 2;
            FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 0] = "Employee Code";
            FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 1] = "Employee Name";
            DataTable dt = new DataTable();
            DataTable dtEmp = new DataTable();
            DataTable Data = new DataTable();
            dt = BL.SelectTrainingExamEnrollment("TypeofQuestion",TxtProgramName.Text,"","");
            dtEmp = BL.SelectTrainingExamEnrollment("BatchEmployee", TxtProgramName.Text,TxtBatchno.Text,"");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxEmployeeLevel.Cols += 1;
                    FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, FlxEmployeeLevel.Cols - 1] = Convert.ToString(dt.Rows[i]["TypeOfQuestion"]);
                }
            }
            if (dtEmp.Rows.Count > 0)
            {
                for (int i = 0; i < dtEmp.Rows.Count; i++)
                {
                    FlxEmployeeLevel.Rows += 1;
                    FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 0] = Convert.ToString(dtEmp.Rows[i]["ParticipantCode"]);
                    FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 1] = Convert.ToString(dtEmp.Rows[i]["ParticipantName"]);
                }
            }
            if (FlxEmployeeLevel.Cols > 0)
            {
                for (int i = 2; i < FlxEmployeeLevel.Cols; i++)
                {
                    FlxEmployeeLevel.ColumnCollection[i].DataType = typeof(Boolean);
                }
            }

            FlxEmployeeLevel.AllowEditing = true;
            FlxEmployeeLevel.ColumnCollection[0].AllowEditing = false;
            FlxEmployeeLevel.ColumnCollection[1].AllowEditing = false;
            FlxEmployeeLevel.AutoSizeCols();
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
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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
            DtData.Columns.Add(new DataColumn("Employee", typeof(string)));
            DtData.Columns.Add(new DataColumn("TypeOfQuestionc", typeof(string)));
            DtData.Columns.Add(new DataColumn("SelectedData", typeof(int)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 1; i < FlxEmployeeLevel.Rows; i++)
            {
                for (int j = 2; j < FlxEmployeeLevel.Cols; j++)
                {
                    if (Convert.ToInt32(FlxEmployeeLevel[i, j]) == 1)
                    {
                        DRow = DtData.NewRow();
                        DRow["EntryNo"] = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                        DRow["Employee"] = Convert.ToString(FlxEmployeeLevel[i, 0]);
                        DRow["TypeOfQuestionc"] = Convert.ToString(FlxEmployeeLevel[0, j]);
                        DRow["SelectedData"] = Convert.ToInt32(FlxEmployeeLevel[i, j]);
                        DRow["SlNo"] = Convert.ToInt64(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
            }

            DtInsert = BL.InsertTrainingExamEnrollment(TxtEntryNo.Text + "/" + TxtAccyear.Text, DTPEnt.Text,TxtProgramName.Text,TxtBatchno.Text,MdlAuto.StrUserName, DTPEnt.Text,MdlAuto.SystemIP,
                TxtAccyear.Text, _intIncNo.ToString(), DtAllocate, FlagType);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlxEmployeeLevel.Rows = 1;
                FlxEmployeeLevel.Rows = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Training Exam Enrollment");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
                {
                    DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                //Process();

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
            Filldt = BL.SelectTrainingExamEnrollment("Fill", TxtSEntryNo.Text, DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["ProgramName"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 4] = Convert.ToString(Filldt.Rows[i]["BatchNo"]);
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
                    _intIncNo = SW.SWGetMaxCode1("Tbl_TrainingExamEnrollmentHD", "IncNo", "1", "1", "AccYear", SWOT_MFG.MdlAuto.StrAccYear);
                    TxtEntryNo.Text = "TE" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    //DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    //}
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
                    case "EnrollProgram":
                        SW.SWComSearch("TrainingCallSearch", "EnrollProgram", "EnrollProgram", "", "", "", "", "", "", "", "", "");
                        break;
                    case "EnrollBatchno":
                        SW.SWComSearch("TrainingCallSearch", "EnrollBatchno", "EnrollBatchno", TxtProgramName.Text, "", "", "", "", "", "", "", "");
                        break;
                    case "EnrollEntry":
                        SW.SWComSearch("TrainingCallSearch", "EnrollEntry", "EnrollEntry", DTP1.Text, DTP2.Text, "", "", "", "", "", "", "");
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
                    case "EnrollProgram":
                        TxtProgramName.Text = FrmViewNew.listvar;
                        break;
                    case "EnrollBatchno":
                        TxtBatchno.Text = FrmViewNew.listvar;
                        Process();
                        break;
                    case "EnrollEntry":
                        TxtSEntryNo.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void programCallSearch()
        {
            Callsearch("EnrollProgram");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingExamEnrollment");
            FrmV.Show(this);
        }
        private void EntryCallSearch()
        {
            Callsearch("EnrollEntry");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingExamEnrollment");
            FrmV.Show(this);
        }
        private void BatchCallSearch()
        {
            if (TxtProgramName.Text != "")
            {
                Callsearch("EnrollBatchno");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingExamEnrollment");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Program Name Should not be empty", SW.strCompanyName);
                TxtProgramName.Focus();
            }
        }
        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Training", "Training Exam Enrollment");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlxEmployeeLevel.Rows = 1;
                    FlxEmployeeLevel.Rows = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    //Process();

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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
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

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            FlxParticipants.Rows.Count = 1;
            Filldt = BL.SelectTrainingExamEnrollment("Get", TxtSEntryNo.Text, DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["ProgramName"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 4] = Convert.ToString(Filldt.Rows[i]["BatchNo"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxParticipants);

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
        public void DisplayHeaderTable(String FlagType, String ProgramName)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.SelectTrainingExamEnrollment("SelectHd", ProgramName, DTP1.Text, DTP2.Text);
                if (DS.Rows.Count > 0)
                {
                    TxtProgramName.Text = Convert.ToString(DS.Rows[0]["ProgramName"]);
                    TxtBatchno.Text = Convert.ToString(DS.Rows[0]["BatchNo"]);
                    DTPEnt.Text = Convert.ToDateTime(DS.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                    TxtAccyear.Text = Convert.ToString(DS.Rows[0]["AccYear"]);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String FlagType, String ProgramName)
        {
            FlxEmployeeLevel.Rows = 1;
            FlxEmployeeLevel.Cols = 2;
            FlxEmployeeLevel.FixedCols = 2;
            FlxEmployeeLevel.FrozenCols = 2;
            FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 0] = "Employee Code";
            FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 1] = "Employee Name";
            DataTable dt = new DataTable();
            DataTable dtEmp = new DataTable();
            DataTable Data = new DataTable();
            dt = BL.SelectTrainingExamEnrollment("TypeofQuestion", TxtProgramName.Text, "", "");
            dtEmp = BL.SelectTrainingExamEnrollment("BatchEmployee", TxtProgramName.Text, TxtBatchno.Text, "");
            Data = BL.SelectTrainingExamEnrollment("SelectDt", ProgramName, "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxEmployeeLevel.Cols += 1;
                    FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, FlxEmployeeLevel.Cols - 1] = Convert.ToString(dt.Rows[i]["TypeOfQuestion"]);
                }
            }
            if (dtEmp.Rows.Count > 0)
            {
                for (int i = 0; i < dtEmp.Rows.Count; i++)
                {
                    FlxEmployeeLevel.Rows += 1;
                    FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 0] = Convert.ToString(dtEmp.Rows[i]["ParticipantCode"]);
                    FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 1] = Convert.ToString(dtEmp.Rows[i]["ParticipantName"]);
                }
            }
            if (FlxEmployeeLevel.Cols > 0)
            {
                for (int i = 2; i < FlxEmployeeLevel.Cols; i++)
                {
                    FlxEmployeeLevel.ColumnCollection[i].DataType = typeof(Boolean);
                }
            }
            if (Data.Rows.Count > 0)
            {
                if (FlxEmployeeLevel.Cols > 0)
                {
                    if (FlxEmployeeLevel.Rows > 0)
                    {
                        for (int A = 1; A < FlxEmployeeLevel.Rows; A++)
                        {
                            for (int m = 2; m < FlxEmployeeLevel.Cols; m++)
                            {
                                var Results = from Row in Data.AsEnumerable()
                                              where Row.Field<string>("Employee") == Convert.ToString(FlxEmployeeLevel[A, 0]) &&
                                              Row.Field<string>("TypeOfQuestion") == Convert.ToString(FlxEmployeeLevel[0, m])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    FlxEmployeeLevel[A, m] = Convert.ToBoolean(Found1.Rows[0]["SelectedData"]);
                                }
                            }
                        }
                    }


                }
            }
            FlxEmployeeLevel.AllowEditing = true;
            FlxEmployeeLevel.ColumnCollection[0].AllowEditing = false;
            FlxEmployeeLevel.ColumnCollection[1].AllowEditing = false;
            FlxEmployeeLevel.AutoSizeCols();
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
                            if (FlxParticipants.ColSel == 5)
                            {

                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlxParticipants[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0];
                                DisplayHeaderTable("SelectHd", Convert.ToString(FlxParticipants[selectedRow, 1]));
                                DisplayDtTable("SelectDt", Convert.ToString(FlxParticipants[selectedRow, 1]));
                                tabControl1.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Training", "Training Exam Enrollment");
                            }
                            else if (FlxParticipants.ColSel == 6)
                            {
                                StrAction = "Delete";
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectTrainingExamEnrollment("Delete", Convert.ToString(FlxParticipants[selectedRow, 1]), DTP1.Text, DTP2.Text);
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FlxParticipants.Rows.Count = 1;
                                    FlxParticipants.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    SW.SetFunctionalrights("Training", "Training Exam Enrollment");
                                    FillGrid();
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

        private void FrmTrainingExamEnrollment_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Training Exam Enrollment");
            CodeGen();
            DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            //Process();
        }

        private void TxtProgramName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                programCallSearch();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProgramName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    programCallSearch();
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

        private void TxtProgramName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    programCallSearch();
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProgramName_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtProgramName_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void TxtBatchno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                BatchCallSearch();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBatchno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    BatchCallSearch();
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

        private void TxtBatchno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    BatchCallSearch();
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtBatchno_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtBatchno_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                EntryCallSearch();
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
                    EntryCallSearch();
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
                    EntryCallSearch();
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

    }
}
