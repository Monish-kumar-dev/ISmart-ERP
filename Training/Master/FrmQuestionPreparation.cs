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
    public partial class FrmQuestionPreparation : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmQuestionPreparation()
        {
            InitializeComponent();
        }

        private void FrmQuestionPreparation_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Question Preparation");
            CodeGen();
            ComboType();
            CmbQuestionType.Text = "Theory";
        }
        private void ComboType()
        {
            DataTable dt = new DataTable();
            dt = BL.selectQuestionPreparation("Type", "", "", "", "");
            CmbSType.Items.Clear();
            CmbSType.Items.Add("Training");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    CmbSType.Items.Add(Convert.ToString(dt.Rows[i]["level"]));
                }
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
                if (CmbQuestionType.Text == "Objective")
                {
                    TxtA.Tag = "S OptionA";
                    TxtB.Tag = "S OptionB";
                    TxtC.Tag = "S OptionC";
                    TxtD.Tag = "S OptionD";
                    CmbCorrectAnswer.Tag = "S Correct Answer";
                }
                else if (CmbQuestionType.Text == "Theory")
                {
                    TxtA.Tag = "";
                    TxtB.Tag = "";
                    TxtC.Tag = "";
                    TxtD.Tag = "";
                    CmbCorrectAnswer.Tag = "";
                }
                
                if (CmbSType.Text != "Training")
                {
                    TxtOpCode.Tag = "S Operation Code";
                }
                else
                {
                    TxtOpCode.Tag = "";
                }
                if (TxtQuestion.Text =="")
                {
                    DataTable dt = new DataTable();
                    dt = BL.selectQuestionPreparation("SelectQuestionTag", TxtPrgmName.Text, "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        TxtQuestion.Tag = "S Type Of Questions";
                    }
                    else
                    {
                        TxtQuestion.Tag = "";
                    }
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

            DtInsert = BL.InsertQuestionPreparation(TxtQuestionNo.Text, CmbQuestionType.Text, TxtPrgmName.Text, MdlAuto.StrAccYearNew, _intIncNo.ToString(), TxtQuestionDescription.Text, TxtA.Text,
                TxtB.Text, TxtC.Text, TxtD.Text, CmbCorrectAnswer.Text, MdlAuto.StrUserName, FlagType, TxtMark.Text, CmbSType.Text, TxtOpCode.Text, TxtQMark.Text, TxtExamTime.Text, TxtQuestion.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //SW.SWCntrlsClear(this);
                TxtQuestionDescription.Clear();
                TxtQMark.Clear();
                TxtA.Clear();
                TxtB.Clear();
                TxtC.Clear();
                TxtD.Clear();
                SW.SetFunctionalrights("Training", "Question Preparation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                CmbCorrectAnswer.SelectedIndex = -1;
                //CmbQuestionType.SelectedIndex = -1;
                //CmbSType.SelectedIndex = -1;
                //ComboType();
                //CmbQuestionType.Text = "Theory";
                TxtOpCode.Visible = false;
                String Mark = SW.SWGet_SumQtyTwo("QuestionMark", "Tbl_QuestionPreparationHD", "SType", CmbSType.Text, "ProgramName", TxtPrgmName.Text);
                if (TxtMark.Text != "")
                {
                    if (Convert.ToDouble(Mark) == Convert.ToDouble(TxtMark.Text))
                    {
                        SW.SWCntrlsClear(this);
                        SW.SetFunctionalrights("Training", "Question Preparation");
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        CodeGen();
                        CmbCorrectAnswer.SelectedIndex = -1;
                        CmbQuestionType.SelectedIndex = -1;
                        CmbSType.SelectedIndex = -1;
                        ComboType();
                        CmbQuestionType.Text = "Theory";
                        TxtOpCode.Visible = false;
                    }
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
            FlxParticipants.Rows.Count = 1;
            Filldt = BL.selectQuestionPreparation("Fill", "", "", DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["QuestionNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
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
                    //_intIncNo = SW.SWGetMaxCode1("Tbl_QuestionPreparationHD", "IncNo", "1", "1", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    _intIncNo = SW.SWGetMaxCode("Tbl_QuestionPreparationHD","IncNo", "1", "1","1","1");
                    TxtQuestionNo.Text = Convert.ToString(String.Format("{0:D1}", _intIncNo));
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
                    case "QuestionPrograms":
                        if (CmbSType.Text != "Training")
                        {
                            SW.SWComSearch("TrainingCallSearch", "QuestionOperation", "QuestionPrograms", CmbSType.Text, "", "", "", "", "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("TrainingCallSearch", "QuestionPrograms", "QuestionPrograms", "", "", "", "", "", "", "", "", "");
                        }
                        break;
                    case "QuestionPreparation":
                        SW.SWComSearch("TrainingCallSearch", "QuestionPreparation", "QuestionPreparation", "", "", "", "", "", "", "", "", "");
                        break;
                    case "QuestionOperation":
                        SW.SWComSearch("TrainingCallSearch", "QuestionOperation", "QuestionOperation", CmbSType.Text, "", "", "", "", "", "", "", "");
                        break;
                    case "TypeOfQues":
                        SW.SWComSearch("TrainingCallSearch", "ProgrammQuestion", "TypeOfQues", TxtPrgmName.Text, "", "", "", "", "", "", "", "");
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
                    case "QuestionPrograms":
                        if (CmbSType.Text != "Training")
                        {
                            TxtPrgmName.Text = FrmViewNew.ListSubVar;
                            TxtOpCode.Text = FrmViewNew.listvar;
                            TxtMark.Focus();
                        }
                        else
                        {
                            TxtPrgmName.Text = FrmViewNew.listvar;
                            TxtMark.Focus();
                        }
                        TxtMark.Text = SW.SWGet_Name("Mark", "Tbl_QuestionPreparationHD", "ProgramName", TxtPrgmName.Text);
                        TxtExamTime.Text = SW.SWGet_Name("ExamTime", "Tbl_QuestionPreparationHD", "ProgramName", TxtPrgmName.Text);
                        break;
                    case "QuestionPreparation":
                        TxtSEntryNo.Text = FrmViewNew.listvar;
                        break;
                    case "QuestionOperation":
                        TxtOpCode.Text = FrmViewNew.listvar;
                        break;
                    case "TypeOfQues":
                        TxtQuestion.Text = FrmViewNew.listvar;
                        TxtMark.Text = SW.SWGet_NameTwo("Mark", "Tbl_QuestionPreparationHD", "ProgramName", TxtPrgmName.Text, "TypeOfQuestion", TxtQuestion.Text);
                        TxtExamTime.Text = SW.SWGet_NameTwo("ExamTime", "Tbl_QuestionPreparationHD", "ProgramName", TxtPrgmName.Text, "TypeOfQuestion", TxtQuestion.Text);
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPrgmName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("QuestionPrograms");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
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
                    Callsearch("QuestionPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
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
                    Callsearch("QuestionPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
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
            if (CmbSType.Text == "")
            {
                MessageBox.Show("Type Should not be empty", SW.strCompanyName);
                return;
            }
            LblHlp.Visible = true;
        }

        private void TxtPrgmName_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
        }

        private void CmbQuestionType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtA.Clear();
            TxtB.Clear();
            TxtD.Clear();
            TxtC.Clear();
            CmbCorrectAnswer.SelectedIndex = -1;
            if (CmbQuestionType.Text == "Objective")
            {
                TxtA.Visible = true;
                TxtB.Visible = true;
                TxtC.Visible = true;
                TxtD.Visible = true;
                CmbCorrectAnswer.Visible = true;
                label4.Visible = true;
                label5.Visible = true;
                label6.Visible = true;
                label7.Visible = true;
                label8.Visible = true;
                label9.Visible = true;
          
            }
            else if (CmbQuestionType.Text == "Theory")
            {

                TxtA.Visible = false;
                TxtB.Visible = false;
                TxtC.Visible = false;
                TxtD.Visible = false;
                CmbCorrectAnswer.Visible = false;
                label4.Visible = false;
                label5.Visible = false;
                label6.Visible = false;
                label7.Visible = false;
                label8.Visible = false;
                label9.Visible = false;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Training", "Question Preparation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    CmbCorrectAnswer.SelectedIndex = -1;
                    CmbQuestionType.SelectedIndex = -1;
                    CmbSType.SelectedIndex = -1;
                    ComboType();
                    CmbQuestionType.Text = "Theory";
                    TxtOpCode.Visible = false;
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

        private void TbCntrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCntrl.SelectedTab.Text == "Edit")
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
                        CodeGen();

                    }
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
        public void DisplayHeaderTable(String FlagType, String ProgramName)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectQuestionPreparation("SelectHd", "", ProgramName, DTP1.Text, DTP2.Text);
                if (DS.Rows.Count > 0)
                {
                    CmbQuestionType.Text = Convert.ToString(DS.Rows[0]["QuestionType"]);
                    TxtPrgmName.Text = Convert.ToString(DS.Rows[0]["ProgramName"]);
                    TxtQuestionDescription.Text = Convert.ToString(DS.Rows[0]["QuestionDescription"]);
                    TxtMark.Text = Convert.ToString(DS.Rows[0]["Mark"]);
                    TxtA.Text = Convert.ToString(DS.Rows[0]["OptionA"]);
                    TxtB.Text = Convert.ToString(DS.Rows[0]["OptionB"]);
                    TxtC.Text = Convert.ToString(DS.Rows[0]["OptionC"]);
                    TxtD.Text = Convert.ToString(DS.Rows[0]["OptionD"]);
                    CmbCorrectAnswer.Text = Convert.ToString(DS.Rows[0]["CorrectAnswer"]);
                    CmbSType.Text = Convert.ToString(DS.Rows[0]["SType"]);
                    TxtOpCode.Text = Convert.ToString(DS.Rows[0]["Opcode"]);
                    TxtQMark.Text = Convert.ToString(DS.Rows[0]["QuestionMark"]);
                    TxtExamTime.Text = Convert.ToString(DS.Rows[0]["ExamTime"]);
                    TxtQuestion.Text = Convert.ToString(DS.Rows[0]["TypeOfQuestion"]);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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
                                //string sp = (Convert.ToString(FlxParticipants[selectedRow, 1]));
                                //string[] sps;
                                //sps = sp.Split("/".ToCharArray());
                                TxtQuestionNo.Text = (Convert.ToString(FlxParticipants[selectedRow, 1]));
                                DisplayHeaderTable("SelectHd", Convert.ToString(FlxParticipants[selectedRow, 1]));
                                TbCntrl.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Training", "Question Preparation");
                            }
                            else if (FlxParticipants.ColSel == 5)
                            {
                                StrAction = "Delete";
                                if (SW.ChkReverseData("This Question", "Tbl_QuestionAnswer", "QuestionNo", Convert.ToString(FlxParticipants[selectedRow, 1]), "", "", "Exam"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteQuestionPreparation("Delete", "", Convert.ToString(FlxParticipants[selectedRow, 1]), DTP1.Text, DTP2.Text);
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        FlxParticipants.Rows.Count = 1;
                                        FlxParticipants.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        SW.SetFunctionalrights("Training", "Question Preparation");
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
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["QuestionNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToString(Filldt.Rows[i]["QuestionType"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["ProgramName"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxParticipants);
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("QuestionPreparation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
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
                    Callsearch("QuestionPreparation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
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
                    Callsearch("QuestionPreparation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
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

        private void TxtMark_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;
            if (!Char.IsDigit(ch) && ch != 8)
            {
                e.Handled = true;
            }
        }

        private void CmbSType_SelectedIndexChanged(object sender, EventArgs e)
        {
        }

        private void TxtOpName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("QuestionOperation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("QuestionOperation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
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

        private void TxtOpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("QuestionOperation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpName_Enter(object sender, EventArgs e)
        {
            label13.Visible = true;
        }

        private void TxtOpName_Leave(object sender, EventArgs e)
        {
            label13.Visible = false;
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;
            if (!Char.IsDigit(ch) && ch != 8)
            {
                e.Handled = true;
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            SW.SetFunctionalrights("Training", "Question Preparation");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            CodeGen();
            CmbCorrectAnswer.SelectedIndex = -1;
            CmbQuestionType.SelectedIndex = -1;
            CmbSType.SelectedIndex = -1;
            ComboType();
            CmbQuestionType.Text = "Theory";
            TxtOpCode.Visible = false;
        }

        private void TxtQMark_Validated(object sender, EventArgs e)
        {
            //SW.NumberFormat(TxtQMark);
            String Mark = "";
            if (TxtQuestion.Text == "")
            {
                Mark = SW.SWGet_SumQtyTwo("QuestionMark", "Tbl_QuestionPreparationHD", "SType", CmbSType.Text, "ProgramName", TxtPrgmName.Text);
            }
            else
            {
                Mark = SW.SWGet_SumQtyThree("QuestionMark", "Tbl_QuestionPreparationHD", "SType", CmbSType.Text, "ProgramName", TxtPrgmName.Text, "TypeOfQuestion", TxtQuestion.Text);
            }
            if (Mark != "")
            {
                if (TxtQMark.Text != "")
                {
                    if (TxtMark.Text != "")
                    {
                        if ((Convert.ToDouble(Mark) + Convert.ToDouble(TxtQMark.Text)) > Convert.ToDouble(TxtMark.Text))
                        {
                            MessageBox.Show("Mark should not be greater than Program overall Mark", SW.strCompanyName);
                            TxtQMark.Clear();
                            TxtQMark.Focus();
                            return;
                        }
                    }
                }
            }
        }

        private void TxtQMark_Validating(object sender, CancelEventArgs e)
        {
                   String Mark="";
                   if (TxtQuestion.Text == "")
                   {
                       Mark = SW.SWGet_SumQtyTwo("QuestionMark", "Tbl_QuestionPreparationHD", "SType", CmbSType.Text, "ProgramName", TxtPrgmName.Text);
                   }
                   else
                   {
                       Mark = SW.SWGet_SumQtyThree("QuestionMark", "Tbl_QuestionPreparationHD", "SType", CmbSType.Text, "ProgramName", TxtPrgmName.Text, "TypeOfQuestion", TxtQuestion.Text);
                   }
            if (Mark != "")
            {
                if(TxtQMark.Text!="")
                {
                    if (TxtMark.Text != "")
                    {
                        if ((Convert.ToDouble(Mark) + Convert.ToDouble(TxtQMark.Text)) > Convert.ToDouble(TxtMark.Text))
                        {
                            MessageBox.Show("Mark should not be greater than Program overall Mark", SW.strCompanyName);
                            //MessageBox.Show("Invalid Mark", SW.strCompanyName);
                            TxtQMark.Clear();
                            TxtQMark.Focus();
                            return;
                        }
                    }
                }
            }
        }

        private void TxtExamTime_KeyPress(object sender, KeyPressEventArgs e)
        {
            char ch = e.KeyChar;
            if (!Char.IsDigit(ch) && ch != 8)
            {
                e.Handled = true;
            }
        }

        private void TxtExamTime_Validated(object sender, EventArgs e)
        {
           // SW.NumberFormat(TxtExamTime);
        }

        private void TxtMark_Validated(object sender, EventArgs e)
        {
          //  SW.NumberFormat(TxtMark);
        }

        private void TxtQuestion_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TypeOfQues");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtQuestion_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("TypeOfQues");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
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

        private void TxtQuestion_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("TypeOfQues");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionPreparation");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

    }
}
