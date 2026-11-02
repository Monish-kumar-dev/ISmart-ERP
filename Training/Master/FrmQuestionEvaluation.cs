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
    public partial class FrmQuestionEvaluation : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        Double overallMark = 0;
        public FrmQuestionEvaluation()
        {
            InitializeComponent();
        }

        private void FrmQuestionEvaluation_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Question Evaluation");
            CodeGen();
            DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }
        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_QuestionEvaluationHD", "IncNo", "1", "1", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", _intIncNo));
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
                    case "QEvaluationPrograms":
                        SW.SWComSearch("TrainingCallSearch", "QEvaluationPrograms", "QEvaluationPrograms", "", "", "", "", "", "", "", "", "");
                        break;
                    case "QEvaluationEmployee":
                        SW.SWComSearch("TrainingCallSearch", "QEvaluationEmployee", "QEvaluationEmployee", TxtPrgmName.Text, "", "", "", "", "", "", "", "");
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
                    case "QEvaluationEmployee":
                        TxtEmpCode.Text = FrmViewNew.listvar;
                        TxtEmpName.Text = FrmViewNew.ListSubVar;
                        TxtBatchNo.Text = FrmViewNew.ListSubVar1;
                        DataSet dt = new DataSet();
                        dt = BL.SelectQuestionEvaluation("Questions", TxtPrgmName.Text, TxtEmpCode.Text, "0","", TxtBatchNo.Text);
                        if (dt.Tables[1].Rows.Count > 0)
                        {
                            LblQuestionNo.Text = Convert.ToString(dt.Tables[1].Rows[0]["slno"]);
                            lblQuestionDescription.Text = Convert.ToString(dt.Tables[1].Rows[0]["QuestionDescription"]);
                            //LblEvaluatedQuestion.Text = " 0 " + "/ " + Convert.ToString(dt.Tables[0].Rows[0]["Questions"]);
                            LblEvaluatedQuestion.Text = "Evaluated Questions" + LblQuestionNo.Text + ". of " + Convert.ToString(dt.Tables[0].Rows[0]["Questions"]);
                            FlxQuestion.Rows = 1;
                            FlxQuestion.Cols = 0;
                            for (int i = 0; i < Convert.ToInt64(dt.Tables[0].Rows[0]["Questions"]); i++)
                            {
                                FlxQuestion.Cols += 1;
                                FlxQuestion.set_ColWidth(FlxQuestion.Cols - 1, 50);
                                FlxQuestion[0, FlxQuestion.Cols - 1] = i + 1;
                            }
                            String QMark = SW.SWGet_Name("QuestionMark", "Tbl_QuestionPreparationHD", "QuestionDescription", Convert.ToString(dt.Tables[1].Rows[0]["QuestionDescription"]));
                            if (QMark != "")
                            {
                                lblTotQuestionMarks.Text = Convert.ToString(Math.Round(Convert.ToDouble(QMark)));
                            }
                            else
                            {
                                lblTotQuestionMarks.Text = "0";
                                //lblTotQuestionMarks.Text = "0";
                            }
                            LblOverAllMarks.Text = " 0 " + "/ " + TxtTotalMarks.Text;
                            if (Convert.ToString(dt.Tables[1].Rows[0]["QuestionType"]) == "Theory")
                            {
                                GrpOption.Visible = false;
                                TxtAnswers.Visible = true;
                                TxtAnswers.Text = Convert.ToString(dt.Tables[1].Rows[0]["TheoryAnswer"]);
                            }
                            else
                            {
                                GrpOption.Visible = true;
                                OptionA.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionA"]);
                                OptionB.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionB"]);
                                OptionC.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionC"]);
                                OptionD.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionD"]);
                                TxtAnswers.Visible = false;
                                if (Convert.ToString(dt.Tables[1].Rows[0]["AnsA"]) == "1")
                                {
                                    OptionA.Checked = true;
                                }
                                else
                                {
                                    OptionA.Checked = false;
                                }
                                if (Convert.ToString(dt.Tables[1].Rows[0]["AnsB"]) == "1")
                                {
                                    OptionB.Checked = true;
                                }
                                else
                                {
                                    OptionB.Checked = false;
                                }
                                if (Convert.ToString(dt.Tables[1].Rows[0]["AnsC"]) == "1")
                                {
                                    OptionC.Checked = true;
                                }
                                else
                                {
                                    OptionC.Checked = false;
                                }
                                if (Convert.ToString(dt.Tables[1].Rows[0]["AnsD"]) == "1")
                                {
                                    OptionD.Checked = true;
                                }
                                else
                                {
                                    OptionD.Checked = false;
                                }
                                if (Convert.ToString(dt.Tables[1].Rows[0]["AnsA"]) == "1" && Convert.ToString(dt.Tables[1].Rows[0]["CorrectAnswer"]) == "A" || Convert.ToString(dt.Tables[1].Rows[0]["AnsB"]) == "1" && Convert.ToString(dt.Tables[1].Rows[0]["CorrectAnswer"]) == "B" || Convert.ToString(dt.Tables[1].Rows[0]["AnsC"]) == "1" && Convert.ToString(dt.Tables[1].Rows[0]["CorrectAnswer"]) == "C" || Convert.ToString(dt.Tables[1].Rows[0]["AnsD"]) == "1" && Convert.ToString(dt.Tables[1].Rows[0]["CorrectAnswer"]) == "D")
                                {
                                    ChkCorrect.Checked = true;
                                    TxtMark.Text = Convert.ToString(dt.Tables[1].Rows[0]["Mark"]);
                                }
                                else
                                {
                                    ChkWrong.Checked = true;
                                }
                            }
                        }
                        break;
                    case "QEvaluationPrograms":
                        TxtPrgmName.Text = FrmViewNew.listvar;
                        //TxtTotalMarks.Text = SW.SWGet_Name("Mark", "Tbl_QuestionPreparationHD", "ProgramName", FrmViewNew.listvar);
                        dt = BL.SelectQuestionEvaluation("Mark", TxtPrgmName.Text, TxtEmpCode.Text, "0", "", TxtBatchNo.Text);
                        if(dt.Tables[0].Rows.Count>0)
                        {
                            TxtTotalMarks.Text = Convert.ToString(dt.Tables[0].Rows[0]["Mark"]);
                        }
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
                Callsearch("QEvaluationPrograms");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionEvaluation");
                FrmV.Show(this);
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

        private void TxtPrgmName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("QEvaluationPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionEvaluation");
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
                    Callsearch("QEvaluationPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionEvaluation");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPrgmName_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
        }

        private void TxtEmpName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("QEvaluationEmployee");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionEvaluation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("QEvaluationEmployee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionEvaluation");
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

        private void TxtEmpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("QEvaluationEmployee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "QuestionEvaluation");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpName_Leave(object sender, EventArgs e)
        {
            label4.Visible = true;
        }

        private void TxtEmpName_Enter(object sender, EventArgs e)
        {
            label4.Visible = false;
        }

        private void BtnSubmit_Click_2(object sender, EventArgs e)
        {
            int check=0;
            if (ChkCorrect.Checked == true)
            {
                check = check + 1;
                if (TxtMark.Text == "")
                {
                    MessageBox.Show("Please Provide a Mark", SW.strCompanyName);
                    TxtMark.Focus();
                    return;
                }
            }
            if (ChkWrong.Checked == true)
            {
                check = check + 1;
            }
            if (check == 0)
            {
                MessageBox.Show("Please select the option either this Question Correct or Wrong", SW.strCompanyName);
                return;
            }
            String Status = "";
            if (ChkWrong.Checked == true)
            {
                Status = "Wrong";
            }
            else if (ChkCorrect.Checked == true)
            {
                Status = "Correct";
            }
            DataTable DtInsert = new DataTable();
            DtInsert = BL.InsertQuestionEvaluation(TxtEntryNo.Text + "/" + TxtAccyear.Text, DTPEnt.Text, TxtAccyear.Text, _intIncNo.ToString(),
               TxtPrgmName.Text, TxtEmpCode.Text, TxtBatchNo.Text, MdlAuto.StrUserName, "Insert", lblQuestionDescription.Text, Status, TxtMark.Text,LblQuestionNo.Text);
            FlxData(TxtEntryNo.Text + "/" + TxtAccyear.Text, "", LblQuestionNo.Text, "");
            ChkCorrect.Checked = false;
            ChkWrong.Checked = false;
            DataSet dt = new DataSet();
            dt = BL.SelectQuestionEvaluation("Questions", TxtPrgmName.Text, TxtEmpCode.Text, LblQuestionNo.Text, "0", TxtBatchNo.Text);
            //LblEvaluatedQuestion.Text = LblQuestionNo.Text + "/ " + Convert.ToString(dt.Tables[0].Rows[0]["Questions"]);
            LblEvaluatedQuestion.Text = "Evaluated Questions" + LblQuestionNo.Text + ". of " + Convert.ToString(dt.Tables[0].Rows[0]["Questions"]);
            if (dt.Tables[1].Rows.Count > 0)
            {
                lblTotQuestionMarks.Text = Convert.ToString(dt.Tables[1].Rows[0]["Mark"]);
                LblQuestionNo.Text = Convert.ToString(dt.Tables[1].Rows[0]["slno"]);
                lblQuestionDescription.Text = Convert.ToString(dt.Tables[1].Rows[0]["QuestionDescription"]);
                LblEvaluatedQuestion.Text = "Evaluated Questions" + LblQuestionNo.Text + ". of " + Convert.ToString(dt.Tables[0].Rows[0]["Questions"]);
                TxtMark.Clear();
                if (Convert.ToString(dt.Tables[1].Rows[0]["QuestionType"]) == "Theory")
                {
                    GrpOption.Visible = false;
                    TxtAnswers.Visible = true;
                    TxtAnswers.Text = Convert.ToString(dt.Tables[1].Rows[0]["TheoryAnswer"]);
                }
                else
                {
                    GrpOption.Visible = true;
                    OptionA.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionA"]);
                    OptionB.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionB"]);
                    OptionC.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionC"]);
                    OptionD.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionD"]);
                    TxtAnswers.Visible = false;
                    if (Convert.ToString(dt.Tables[1].Rows[0]["AnsA"]) == "1")
                    {
                        OptionA.Checked = true;
                    }
                    else
                    {
                        OptionA.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[1].Rows[0]["AnsB"]) == "1")
                    {
                        OptionB.Checked = true;
                    }
                    else
                    {
                        OptionB.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[1].Rows[0]["AnsC"]) == "1")
                    {
                        OptionC.Checked = true;
                    }
                    else
                    {
                        OptionC.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[1].Rows[0]["AnsD"]) == "1")
                    {
                        OptionD.Checked = true;
                    }
                    else
                    {
                        OptionD.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[1].Rows[0]["AnsA"]) == "1" && Convert.ToString(dt.Tables[1].Rows[0]["CorrectAnswer"]) == "A" || Convert.ToString(dt.Tables[1].Rows[0]["AnsB"]) == "1" && Convert.ToString(dt.Tables[1].Rows[0]["CorrectAnswer"]) == "B" || Convert.ToString(dt.Tables[1].Rows[0]["AnsC"]) == "1" && Convert.ToString(dt.Tables[1].Rows[0]["CorrectAnswer"]) == "C" || Convert.ToString(dt.Tables[1].Rows[0]["AnsD"]) == "1" && Convert.ToString(dt.Tables[1].Rows[0]["CorrectAnswer"]) == "D")
                    {
                        ChkCorrect.Checked = true;
                        TxtMark.Text = Convert.ToString(dt.Tables[1].Rows[0]["Mark"]);
                    }
                    else
                    {
                        ChkWrong.Checked = true;
                    }
                }
            }
            else
            {
                MessageBox.Show("Evaluation Completed", SW.strCompanyName);
                if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    string strFormula = "({Tbl_QuestionEvaluationHD.EvaluationNo} = '" + TxtEntryNo.Text + "/" + TxtAccyear.Text + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports//QuestionEvaluation.rpt", strFormula, "all", "", "", 0, "");
                    frmrep1.Show();
                }
                else
                {
                    PnlCompleted.Visible = true;
                }
            }
            DataSet QEvaluation = new DataSet();
            QEvaluation = BL.SelectQuestionEvaluation("EvaluationDetails", TxtPrgmName.Text, TxtEmpCode.Text, LblQuestionNo.Text, "", TxtBatchNo.Text);
            if (QEvaluation.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(QEvaluation.Tables[0].Rows[0]["Status"]) == "Wrong")
                {
                    ChkWrong.Checked = true;
                }
                else if (Convert.ToString(QEvaluation.Tables[0].Rows[0]["Status"]) == "Correct")
                {
                    ChkCorrect.Checked = true;
                }
                TxtMark.Text = Convert.ToString(QEvaluation.Tables[0].Rows[0]["Mark"]);
            }
        }

        private void ChkCorrect_CheckedChanged(object sender, EventArgs e)
        {
            ChkWrong.Checked = false;
            if (ChkCorrect.Checked == true)
            {
                LblMark.Visible = true;
                TxtMark.Visible = true;
            }
            else
            {
                LblMark.Visible = false;
                TxtMark.Visible = false;
            }
        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            ChkCorrect.Checked = false;
            if (ChkWrong.Checked == true)
            {
                LblMark.Visible = false;
                TxtMark.Visible = false;
            }
            else
            {
                LblMark.Visible = false;
                TxtMark.Visible = false;
            }
        }

        private void TxtMark_Validating(object sender, CancelEventArgs e)
        {
            if (TxtMark.Text != "")
            {
                overallMark = overallMark + Convert.ToDouble(TxtMark.Text);
                if (Convert.ToDouble(TxtMark.Text) > Convert.ToDouble(lblTotQuestionMarks.Text))
                {
                    MessageBox.Show("Invalid mark", SW.strCompanyName);
                    TxtMark.Clear();
                    return;
                }
                LblOverAllMarks.Text = overallMark + "/ " + TxtTotalMarks.Text;
            }
        }
        public void FlxData(String EmployeeCode = "", String ProgramName = "", String QuestionNo = "", String CQuestionNo = "")
        {
            for (int i = 0; i < FlxQuestion.Cols; i++)
            {
                DataSet dt = new DataSet();
                dt = BL.SelectQuestionEvaluation("AnswerdQuestions", QuestionNo, "", EmployeeCode, "", TxtBatchNo.Text);
                if (dt.Tables[0].Rows.Count > 0)
                {
                    if (Convert.ToString(FlxQuestion[0, i]) == Convert.ToString(dt.Tables[0].Rows[0]["QuestionNo"]))
                    {
                        FlxQuestion.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, i, 0, i, Color.OliveDrab);
                    }
                }
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            //DataTable DtInsert = new DataTable();
            //DtInsert = BL.InsertQuestionEvaluation(TxtEntryNo.Text + "/" + TxtAccyear.Text, DTPEnt.Text, TxtAccyear.Text, _intIncNo.ToString(),
            //   TxtPrgmName.Text, TxtEmpCode.Text, TxtBatchNo.Text, MdlAuto.StrUserName, "Insert", lblQuestionDescription.Text, "", "");

            DataSet dt = new DataSet();
            dt = BL.SelectQuestionEvaluation("Questions", TxtPrgmName.Text, TxtEmpCode.Text, LblQuestionNo.Text, "0", TxtBatchNo.Text);
           // LblEvaluatedQuestion.Text = LblQuestionNo.Text + "/ " + Convert.ToString(dt.Tables[0].Rows[0]["Questions"]);
            LblEvaluatedQuestion.Text = "Evaluated Questions" + LblQuestionNo.Text + ". of " + Convert.ToString(dt.Tables[0].Rows[0]["Questions"]);
            
            if (dt.Tables[2].Rows.Count > 0)
            {
                lblTotQuestionMarks.Text = Convert.ToString(dt.Tables[2].Rows[0]["Mark"]);
                LblQuestionNo.Text = Convert.ToString(dt.Tables[2].Rows[0]["slno"]);
                lblQuestionDescription.Text = Convert.ToString(dt.Tables[2].Rows[0]["QuestionDescription"]);
                LblEvaluatedQuestion.Text = "Evaluated Questions" + LblQuestionNo.Text + ". of " + Convert.ToString(dt.Tables[0].Rows[0]["Questions"]);
                TxtMark.Clear();
                if (Convert.ToString(dt.Tables[2].Rows[0]["QuestionType"]) == "Theory")
                {
                    GrpOption.Visible = false;
                    TxtAnswers.Visible = true;
                    TxtAnswers.Text = Convert.ToString(dt.Tables[2].Rows[0]["TheoryAnswer"]);
                }
                else
                {
                    GrpOption.Visible = true;
                    OptionA.Text = Convert.ToString(dt.Tables[2].Rows[0]["OptionA"]);
                    OptionB.Text = Convert.ToString(dt.Tables[2].Rows[0]["OptionB"]);
                    OptionC.Text = Convert.ToString(dt.Tables[2].Rows[0]["OptionC"]);
                    OptionD.Text = Convert.ToString(dt.Tables[2].Rows[0]["OptionD"]);
                    TxtAnswers.Visible = false;
                    if (Convert.ToString(dt.Tables[2].Rows[0]["AnsA"]) == "1")
                    {
                        OptionA.Checked = true;
                    }
                    else
                    {
                        OptionA.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[2].Rows[0]["AnsB"]) == "1")
                    {
                        OptionB.Checked = true;
                    }
                    else
                    {
                        OptionB.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[2].Rows[0]["AnsC"]) == "1")
                    {
                        OptionC.Checked = true;
                    }
                    else
                    {
                        OptionC.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[2].Rows[0]["AnsD"]) == "1")
                    {
                        OptionD.Checked = true;
                    }
                    else
                    {
                        OptionD.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[2].Rows[0]["AnsA"]) == "1" && Convert.ToString(dt.Tables[2].Rows[0]["CorrectAnswer"]) == "A" || Convert.ToString(dt.Tables[2].Rows[0]["AnsB"]) == "1" && Convert.ToString(dt.Tables[2].Rows[0]["CorrectAnswer"]) == "B" || Convert.ToString(dt.Tables[2].Rows[0]["AnsC"]) == "1" && Convert.ToString(dt.Tables[2].Rows[0]["CorrectAnswer"]) == "C" || Convert.ToString(dt.Tables[2].Rows[0]["AnsD"]) == "1" && Convert.ToString(dt.Tables[2].Rows[0]["CorrectAnswer"]) == "D")
                    {
                        ChkCorrect.Checked = true;
                    }
                    else
                    {
                        ChkWrong.Checked = true;
                    }
                }
            }
            DataSet QEvaluation = new DataSet();
            QEvaluation = BL.SelectQuestionEvaluation("EvaluationDetails", TxtPrgmName.Text, TxtEmpCode.Text, LblQuestionNo.Text, "",TxtBatchNo.Text);
            if (QEvaluation.Tables[0].Rows.Count >       0)
            {
                if (Convert.ToString(QEvaluation.Tables[0].Rows[0]["Status"]) == "Wrong")
                {
                    ChkWrong.Checked = true;
                }
                else if (Convert.ToString(QEvaluation.Tables[0].Rows[0]["Status"]) == "Correct")
                {
                    ChkCorrect.Checked = true;
                    TxtMark.Text = Convert.ToString(QEvaluation.Tables[0].Rows[0]["Mark"]);
                }
               
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            
            PnlCompleted.Visible = false;
            DataSet dt = new DataSet();
            dt = BL.SelectQuestionEvaluation("Questions", TxtPrgmName.Text, TxtEmpCode.Text, LblQuestionNo.Text, "", TxtBatchNo.Text);
            if (dt.Tables[1].Rows.Count > 0)
            {
                lblTotQuestionMarks.Text = Convert.ToString(dt.Tables[1].Rows[0]["Mark"]);
                LblQuestionNo.Text = Convert.ToString(dt.Tables[1].Rows[0]["slno"]);
                lblQuestionDescription.Text = Convert.ToString(dt.Tables[1].Rows[0]["QuestionDescription"]);
                LblEvaluatedQuestion.Text = "Evaluated Questions" + LblQuestionNo.Text + ". of " + Convert.ToString(dt.Tables[0].Rows[0]["Questions"]);
                lblTotQuestionMarks.Text = SW.SWGet_Name("Mark", "Tbl_QuestionPreparationHD", "QuestionDescription", Convert.ToString(dt.Tables[1].Rows[0]["QuestionDescription"]));
                LblOverAllMarks.Text = " 0 " + "/ " + TxtTotalMarks.Text;
                if (Convert.ToString(dt.Tables[1].Rows[0]["QuestionType"]) == "Theory")
                {
                    GrpOption.Visible = false;
                    TxtAnswers.Visible = true;
                    TxtAnswers.Text = Convert.ToString(dt.Tables[1].Rows[0]["TheoryAnswer"]);
                }
                else
                {
                    GrpOption.Visible = true;
                    OptionA.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionA"]);
                    OptionB.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionB"]);
                    OptionC.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionC"]);
                    OptionD.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionD"]);
                    TxtAnswers.Visible = false;
                    if (Convert.ToString(dt.Tables[1].Rows[0]["AnsA"]) == "1")
                    {
                        OptionA.Checked = true;
                    }
                    else
                    {
                        OptionA.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[1].Rows[0]["AnsB"]) == "1")
                    {
                        OptionB.Checked = true;
                    }
                    else
                    {
                        OptionB.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[1].Rows[0]["AnsC"]) == "1")
                    {
                        OptionC.Checked = true;
                    }
                    else
                    {
                        OptionC.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[1].Rows[0]["AnsD"]) == "1")
                    {
                        OptionD.Checked = true;
                    }
                    else
                    {
                        OptionD.Checked = false;
                    }
                    if (Convert.ToString(dt.Tables[1].Rows[0]["AnsA"]) == "1" || Convert.ToString(dt.Tables[1].Rows[0]["AnsB"]) == "1" || Convert.ToString(dt.Tables[1].Rows[0]["AnsC"]) == "1" || Convert.ToString(dt.Tables[1].Rows[0]["AnsD"]) == "1")
                    {
                        ChkCorrect.Checked = true;
                    }
                    else
                    {
                        ChkWrong.Checked = true;
                    }
                }
            }
            DataSet QEvaluation = new DataSet();
            QEvaluation = BL.SelectQuestionEvaluation("EvaluationDetails", TxtPrgmName.Text, TxtEmpCode.Text, LblQuestionNo.Text, "",TxtBatchNo.Text);
            if (QEvaluation.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(QEvaluation.Tables[0].Rows[0]["Status"]) == "Wrong")
                {
                    ChkWrong.Checked = true;
                }
                else if (Convert.ToString(QEvaluation.Tables[0].Rows[0]["Status"]) == "Correct")
                {
                    ChkCorrect.Checked = true;
                }
                TxtMark.Text = Convert.ToString(QEvaluation.Tables[0].Rows[0]["Mark"]);
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void FlxQuestion_MouseClick(object sender, MouseEventArgs e)
        {
            if (FlxQuestion.Cols > 0)
            {
                PnlCompleted.Visible = false;
                DataSet dt = new DataSet();
                int Col = FlxQuestion.Col;
                int Colvalue = 0;
                if (Convert.ToString(FlxQuestion[0, Col])!="")
                {
                    Colvalue = Convert.ToInt32(FlxQuestion[0, Col]) - 1;
                }
                dt = BL.SelectQuestionEvaluation("Questions", TxtPrgmName.Text, TxtEmpCode.Text, Convert.ToString(Colvalue), "", TxtBatchNo.Text);
                if (dt.Tables[1].Rows.Count > 0)
                {
                    lblTotQuestionMarks.Text = Convert.ToString(dt.Tables[1].Rows[0]["Mark"]);
                    LblQuestionNo.Text = Convert.ToString(dt.Tables[1].Rows[0]["slno"]);
                    lblQuestionDescription.Text = Convert.ToString(dt.Tables[1].Rows[0]["QuestionDescription"]);
                    LblEvaluatedQuestion.Text = "Evaluated Questions" + LblQuestionNo.Text + ". of " + Convert.ToString(dt.Tables[0].Rows[0]["Questions"]);
                    lblTotQuestionMarks.Text = SW.SWGet_Name("Mark", "Tbl_QuestionPreparationHD", "QuestionDescription", Convert.ToString(dt.Tables[1].Rows[0]["QuestionDescription"]));
                    LblOverAllMarks.Text = " 0 " + "/ " + TxtTotalMarks.Text;
                    if (Convert.ToString(dt.Tables[1].Rows[0]["QuestionType"]) == "Theory")
                    {
                        GrpOption.Visible = false;
                        TxtAnswers.Visible = true;
                        TxtAnswers.Text = Convert.ToString(dt.Tables[1].Rows[0]["TheoryAnswer"]);
                    }
                    else
                    {
                        GrpOption.Visible = true;
                        OptionA.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionA"]);
                        OptionB.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionB"]);
                        OptionC.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionC"]);
                        OptionD.Text = Convert.ToString(dt.Tables[1].Rows[0]["OptionD"]);
                        TxtAnswers.Visible = false;
                        if (Convert.ToString(dt.Tables[1].Rows[0]["AnsA"]) == "1")
                        {
                            OptionA.Checked = true;
                        }
                        else
                        {
                            OptionA.Checked = false;
                        }
                        if (Convert.ToString(dt.Tables[1].Rows[0]["AnsB"]) == "1")
                        {
                            OptionB.Checked = true;
                        }
                        else
                        {
                            OptionB.Checked = false;
                        }
                        if (Convert.ToString(dt.Tables[1].Rows[0]["AnsC"]) == "1")
                        {
                            OptionC.Checked = true;
                        }
                        else
                        {
                            OptionC.Checked = false;
                        }
                        if (Convert.ToString(dt.Tables[1].Rows[0]["AnsD"]) == "1")
                        {
                            OptionD.Checked = true;
                        }
                        else
                        {
                            OptionD.Checked = false;
                        }
                        if (Convert.ToString(dt.Tables[1].Rows[0]["AnsA"]) == "1" || Convert.ToString(dt.Tables[1].Rows[0]["AnsB"]) == "1" || Convert.ToString(dt.Tables[1].Rows[0]["AnsC"]) == "1" || Convert.ToString(dt.Tables[1].Rows[0]["AnsD"]) == "1")
                        {
                            ChkCorrect.Checked = true;
                        }
                        else
                        {
                            ChkWrong.Checked = true;
                        }
                    }
                }
                DataSet QEvaluation = new DataSet();
                QEvaluation = BL.SelectQuestionEvaluation("EvaluationDetails", TxtPrgmName.Text, TxtEmpCode.Text, LblQuestionNo.Text, "", TxtBatchNo.Text);
                if (QEvaluation.Tables[0].Rows.Count > 0)
                {
                    if (Convert.ToString(QEvaluation.Tables[0].Rows[0]["Status"]) == "Wrong")
                    {
                        ChkWrong.Checked = true;
                    }
                    else if (Convert.ToString(QEvaluation.Tables[0].Rows[0]["Status"]) == "Correct")
                    {
                        ChkCorrect.Checked = true;
                    }
                    TxtMark.Text = Convert.ToString(QEvaluation.Tables[0].Rows[0]["Mark"]);
                }
            }
        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }
    }
}
