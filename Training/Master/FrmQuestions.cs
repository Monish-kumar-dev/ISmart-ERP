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
    public partial class FrmQuestions : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        string QuestionNo1 = "";
        String ProgramName1 = "", EmployeeCode1 = "", EmployeeName1 = "", BatchNo1 = "";
        TimeSpan StartTime;
        int OrigTime = 0;
        public FrmQuestions(String ProgramName="",String EmployeeCode="", String EmployeeName="",String QuestionCount="",String ExamTime="",String BatchNo="")
        {
            InitializeComponent();
            LblTime.Text = GetTime();
            timer1.Tick += new EventHandler(timer1_Tick);
            this.timer1.Interval = 1000;
            this.timer1.Enabled = true;
            ProgramName1 = ProgramName;
            EmployeeCode1 = EmployeeCode;
            EmployeeName1 = EmployeeName;
            QuestionNo1 = QuestionCount;
            BatchNo1 = BatchNo;
            OrigTime = Convert.ToInt32(60) * Convert.ToInt32(ExamTime);
        }
        private void timer1_Tick(object sender, EventArgs e)
        {
            //LblTime.Text = GetTime();
            OrigTime--;
            LblTime.Text = (OrigTime / 60) >= 10 ? (OrigTime / 60).ToString() : "0" + (OrigTime / 60) + ":" + ((OrigTime % 60) >= 10 ? (OrigTime % 60).ToString() : "0" + OrigTime % 60);
            if (Convert.ToString(LblTime.Text) == "00:00")
            {
                MessageBox.Show("Time Elapsed", SW.strCompanyName);
                this.Close();
                FrmExamlogin PO1 = new FrmExamlogin();
                PO1.Dock = DockStyle.None;
                PO1.Location = new Point(1, 0);
                PO1.StartPosition = FormStartPosition.CenterScreen;
                PO1.Show();
                PO1.BringToFront();
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void FrmQuestions_Load(object sender, EventArgs e)
        {
            label4.Text = "Question 1. of "+ QuestionNo1;
            FlxQuestion.Rows = 1;
            FlxQuestion.Cols = 0;
            for (int i = 0; i < Convert.ToInt64(QuestionNo1); i++)
            {
                FlxQuestion.Cols += 1;
                FlxQuestion.set_ColWidth(FlxQuestion.Cols - 1, 50);
                FlxQuestion[0, FlxQuestion.Cols - 1] = i + 1;
            }
            LblPgm.Text = ProgramName1;
            LblEmployee.Text = EmployeeName1;
            DataTable dt = new DataTable();
            dt = BL.SelectExamDetail("Questions", ProgramName1, "1", "", "", EmployeeCode1);
            if (dt.Rows.Count > 0)
            {
                VisibleTrue(Convert.ToString(dt.Rows[0]["QuestionType"]));
                LblQno.Text = Convert.ToString(dt.Rows[0]["QuestionNo"]);
                lblQN.Text = Convert.ToString(dt.Rows[0]["QuestionNumber"]);
                LblQuestion.Text = "\t\t" + Convert.ToString(dt.Rows[0]["QuestionDescription"]);
                OptionA.Text = Convert.ToString(dt.Rows[0]["OptionA"]);
                OptionB.Text = Convert.ToString(dt.Rows[0]["OptionB"]);
                OptionC.Text = Convert.ToString(dt.Rows[0]["OptionC"]);
                OptionD.Text = Convert.ToString(dt.Rows[0]["OptionD"]);
            }
            BtnPrevious.Visible = false;
            OptionA.Checked = false;
            OptionB.Checked = false;
            OptionC.Checked = false;
            OptionD.Checked = false;
            timer1.Start();
        }
        public void VisibleTrue(String QuestionType = "")
        {
            if (QuestionType == "Objective")
            {
                OptionA.Visible = true;
                OptionB.Visible = true;
                OptionC.Visible = true;
                OptionD.Visible = true;
                TxtTheory.Visible = false;
            }
            else if (QuestionType == "Theory")
            {
                OptionA.Visible = false;
                OptionB.Visible = false;
                OptionC.Visible = false;
                OptionD.Visible = false;
                TxtTheory.Visible = true;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            DataTable DtInsert = new DataTable();
            int Rb1 = 0, Rb2 = 0, Rb3 = 0, Rb4 = 0;
            if (OptionA.Checked == true)
            {
                Rb1 = 1;
            }
            else
            {
                Rb1 = 0;
            }
            if (OptionB.Checked == true)
            {
                Rb2 = 1;
            }
            else
            {
                Rb2 = 0;
            }
            if (OptionC.Checked == true)
            {
                Rb3 = 1;
            }
            else
            {
                Rb3 = 0;
            }
            if (OptionD.Checked == true)
            {
                Rb4 = 1;
            }
            else
            {
                Rb4 = 0;
            }
            DtInsert = BL.InsertExamQuestionDetails(EmployeeCode1, ProgramName1, LblQno.Text, lblQN.Text, MdlAuto.StrUserName, Convert.ToString(Rb1), Convert.ToString(Rb2), Convert.ToString(Rb3), Convert.ToString(Rb4),TxtTheory.Text,BatchNo1);
            FlxData(EmployeeCode1, ProgramName1, LblQno.Text, lblQN.Text);
            LblPgm.Text = ProgramName1;
            LblEmployee.Text = EmployeeName1;
            DataTable dt = new DataTable();
            dt = BL.SelectExamDetail("Questions", ProgramName1, Convert.ToString(Convert.ToDouble(lblQN.Text) + 1), "", "", EmployeeCode1);
            if (dt.Rows.Count > 0)
            {
                BtnPrevious.Visible = true;
                VisibleTrue(Convert.ToString(dt.Rows[0]["QuestionType"]));
                LblQno.Text = Convert.ToString(dt.Rows[0]["QuestionNo"]);
                lblQN.Text = Convert.ToString(dt.Rows[0]["QuestionNumber"]);
                LblQuestion.Text = "\t\t"+ Convert.ToString(dt.Rows[0]["QuestionDescription"]);
                OptionA.Text = Convert.ToString(dt.Rows[0]["OptionA"]);
                OptionB.Text = Convert.ToString(dt.Rows[0]["OptionB"]);
                OptionC.Text = Convert.ToString(dt.Rows[0]["OptionC"]);
                OptionD.Text = Convert.ToString(dt.Rows[0]["OptionD"]);
                label4.Text = "Question "+lblQN.Text+". of " + QuestionNo1;
            }
            else
            {
                TxtTheory.Visible = false;
                PnlCompleted.Visible = true;
            }
            DataTable dtgetdata = new DataTable();
            dtgetdata = BL.SelectExamDetail("QuestionAnswer", ProgramName1, EmployeeCode1, LblQno.Text, lblQN.Text, EmployeeCode1);
            if (dtgetdata.Rows.Count > 0)
            {
                if (Convert.ToString(dtgetdata.Rows[0]["OptionA"]) == "1")
                {
                    OptionA.Checked = true;
                }
                else
                {
                    OptionA.Checked = false;
                }
                if (Convert.ToString(dtgetdata.Rows[0]["OptionB"]) == "1")
                {
                    OptionB.Checked = true;
                }
                else
                {
                    OptionB.Checked = false;
                }
                if (Convert.ToString(dtgetdata.Rows[0]["OptionC"]) == "1")
                {
                    OptionC.Checked = true;
                }
                else
                {
                    OptionC.Checked = false;
                }
                if (Convert.ToString(dtgetdata.Rows[0]["OptionD"]) == "1")
                {
                    OptionD.Checked = true;
                }
                else
                {
                    OptionD.Checked = false;
                }
                TxtTheory.Text = Convert.ToString(dtgetdata.Rows[0]["TheoryAnswer"]);
            }
            else
            {
                OptionA.Checked = false;
                OptionB.Checked = false;
                OptionC.Checked = false;
                OptionD.Checked = false;
                TxtTheory.Clear();
            }
            

        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            if ((Convert.ToDouble(lblQN.Text) - 1) >= 1)
            {
                LblPgm.Text = ProgramName1;
                LblEmployee.Text = EmployeeName1;
                DataTable dt = new DataTable();
                dt = BL.SelectExamDetail("Questions", ProgramName1, Convert.ToString(Convert.ToDouble(lblQN.Text) - 1), "", "", EmployeeCode1);
                if (dt.Rows.Count > 0)
                {
                    BtnPrevious.Visible = true;
                    VisibleTrue(Convert.ToString(dt.Rows[0]["QuestionType"]));
                    LblQno.Text = Convert.ToString(dt.Rows[0]["QuestionNo"]);
                    lblQN.Text = Convert.ToString(dt.Rows[0]["QuestionNumber"]);
                    LblQuestion.Text = "\t\t" + Convert.ToString(dt.Rows[0]["QuestionDescription"]);
                    OptionA.Text = Convert.ToString(dt.Rows[0]["OptionA"]);
                    OptionB.Text = Convert.ToString(dt.Rows[0]["OptionB"]);
                    OptionC.Text = Convert.ToString(dt.Rows[0]["OptionC"]);
                    OptionD.Text = Convert.ToString(dt.Rows[0]["OptionD"]);
                    label4.Text = "Question " + lblQN.Text + ". of " + QuestionNo1;
                }
                DataTable dtgetdata = new DataTable();
                dtgetdata = BL.SelectExamDetail("QuestionAnswer", ProgramName1, EmployeeCode1, LblQno.Text, lblQN.Text, EmployeeCode1);
                if (dtgetdata.Rows.Count > 0)
                {
                    if (Convert.ToString(dtgetdata.Rows[0]["OptionA"]) == "1")
                    {
                        OptionA.Checked = true;
                    }
                    else
                    {
                        OptionA.Checked = false;
                    }
                    if (Convert.ToString(dtgetdata.Rows[0]["OptionB"]) == "1")
                    {
                        OptionB.Checked = true;
                    }
                    else
                    {
                        OptionB.Checked = false;
                    }
                    if (Convert.ToString(dtgetdata.Rows[0]["OptionC"]) == "1")
                    {
                        OptionC.Checked = true;
                    }
                    else
                    {
                        OptionC.Checked = false;
                    }
                    if (Convert.ToString(dtgetdata.Rows[0]["OptionD"]) == "1")
                    {
                        OptionD.Checked = true;
                    }
                    else
                    {
                        OptionD.Checked = false;
                    }
                    TxtTheory.Text = Convert.ToString(dtgetdata.Rows[0]["TheoryAnswer"]);
                }

            }

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            LblPgm.Text = ProgramName1;
            LblEmployee.Text = EmployeeName1;
            DataTable dt = new DataTable();
            dt = BL.SelectExamDetail("Questions", ProgramName1, Convert.ToString(Convert.ToDouble(lblQN.Text)), "", "", EmployeeCode1);
            if (dt.Rows.Count > 0)
            {
                PnlCompleted.Visible = false;
                BtnPrevious.Visible = true;
                VisibleTrue(Convert.ToString(dt.Rows[0]["QuestionType"]));
                LblQno.Text = Convert.ToString(dt.Rows[0]["QuestionNo"]);
                lblQN.Text = Convert.ToString(dt.Rows[0]["QuestionNumber"]);
                LblQuestion.Text = "\t\t" + Convert.ToString(dt.Rows[0]["QuestionDescription"]);
                OptionA.Text = Convert.ToString(dt.Rows[0]["OptionA"]);
                OptionB.Text = Convert.ToString(dt.Rows[0]["OptionB"]);
                OptionC.Text = Convert.ToString(dt.Rows[0]["OptionC"]);
                OptionD.Text = Convert.ToString(dt.Rows[0]["OptionD"]);
                label4.Text = "Question " + lblQN.Text + ". of " + QuestionNo1;
            }
            DataTable dtgetdata = new DataTable();
            dtgetdata = BL.SelectExamDetail("QuestionAnswer", ProgramName1, EmployeeCode1, LblQno.Text, lblQN.Text, EmployeeCode1);
            if (dtgetdata.Rows.Count > 0)
            {
                if (Convert.ToString(dtgetdata.Rows[0]["OptionA"]) == "1")
                {
                    OptionA.Checked = true;
                }
                else
                {
                    OptionA.Checked = false;
                }
                if (Convert.ToString(dtgetdata.Rows[0]["OptionB"]) == "1")
                {
                    OptionB.Checked = true;
                }
                else
                {
                    OptionB.Checked = false;
                }
                if (Convert.ToString(dtgetdata.Rows[0]["OptionC"]) == "1")
                {
                    OptionC.Checked = true;
                }
                else
                {
                    OptionC.Checked = false;
                }
                if (Convert.ToString(dtgetdata.Rows[0]["OptionD"]) == "1")
                {
                    OptionD.Checked = true;
                }
                else
                {
                    OptionD.Checked = false;
                }
                TxtTheory.Text = Convert.ToString(dtgetdata.Rows[0]["TheoryAnswer"]);
            }
        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            this.Close();
            //FrmExamlogin PO1 = new FrmExamlogin();
            //PO1.Dock = DockStyle.None;
            //PO1.Location = new Point(1, 0);
            //PO1.StartPosition = FormStartPosition.CenterScreen;
            //PO1.Show();
            //PO1.BringToFront();
        }
        public string GetTime()
        {
            string TimeInString = "";
            int hour = DateTime.Now.Hour;
            int min = DateTime.Now.Minute;
            int sec = DateTime.Now.Second;

            TimeInString = (hour < 10) ? "0" + hour.ToString() : hour.ToString();
            TimeInString += ":" + ((min < 10) ? "0" + min.ToString() : min.ToString());
            TimeInString += ":" + ((sec < 10) ? "0" + sec.ToString() : sec.ToString());
            return TimeInString;
        }
        public void FlxData(String EmployeeCode = "", String ProgramName = "", String QuestionNo = "", String CQuestionNo = "")
        {
            for (int i = 0; i < FlxQuestion.Cols; i++)
            {
                DataTable dt = new DataTable();
                dt = BL.SelectExamDetail("AnswerdQuestions", ProgramName, EmployeeCode, QuestionNo, CQuestionNo, EmployeeCode1);
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToString(FlxQuestion[0, i]) == Convert.ToString(dt.Rows[0]["CQuestionNo"]))
                    {
                        FlxQuestion.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, i, 0, i, Color.OliveDrab);
                    }
                }
            }
        }

        private void FlxQuestion_MouseClick(object sender, MouseEventArgs e)
        {
            
        }

        private void FlxQuestion_MouseClick_1(object sender, MouseEventArgs e)
        {
            PnlCompleted.Visible = false;
            if (FlxQuestion.Cols > 0)
            {
                int Col = FlxQuestion.Col;
                if (Convert.ToString(FlxQuestion[0, Col]) != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.SelectExamDetail("Questions", ProgramName1, Convert.ToString(FlxQuestion[0, Col]), "", "", EmployeeCode1);
                    if (dt.Rows.Count > 0)
                    {
                        BtnPrevious.Visible = true;
                        VisibleTrue(Convert.ToString(dt.Rows[0]["QuestionType"]));
                        LblQno.Text = Convert.ToString(dt.Rows[0]["QuestionNo"]);
                        lblQN.Text = Convert.ToString(dt.Rows[0]["QuestionNumber"]);
                        LblQuestion.Text = "\t\t" + Convert.ToString(dt.Rows[0]["QuestionDescription"]);
                        OptionA.Text = Convert.ToString(dt.Rows[0]["OptionA"]);
                        OptionB.Text = Convert.ToString(dt.Rows[0]["OptionB"]);
                        OptionC.Text = Convert.ToString(dt.Rows[0]["OptionC"]);
                        OptionD.Text = Convert.ToString(dt.Rows[0]["OptionD"]);
                        label4.Text = "Question " + lblQN.Text + ". of " + QuestionNo1;
                    }
                    DataTable dtgetdata = new DataTable();
                    dtgetdata = BL.SelectExamDetail("QuestionAnswer", ProgramName1, EmployeeCode1, Convert.ToString(FlxQuestion[0, Col]), lblQN.Text, EmployeeCode1);
                    if (dtgetdata.Rows.Count > 0)
                    {
                        if (Convert.ToString(dtgetdata.Rows[0]["OptionA"]) == "1")
                        {
                            OptionA.Checked = true;
                        }
                        else
                        {
                            OptionA.Checked = false;
                        }
                        if (Convert.ToString(dtgetdata.Rows[0]["OptionB"]) == "1")
                        {
                            OptionB.Checked = true;
                        }
                        else
                        {
                            OptionB.Checked = false;
                        }
                        if (Convert.ToString(dtgetdata.Rows[0]["OptionC"]) == "1")
                        {
                            OptionC.Checked = true;
                        }
                        else
                        {
                            OptionC.Checked = false;
                        }
                        if (Convert.ToString(dtgetdata.Rows[0]["OptionD"]) == "1")
                        {
                            OptionD.Checked = true;
                        }
                        else
                        {
                            OptionD.Checked = false;
                        }
                        TxtTheory.Text = Convert.ToString(dtgetdata.Rows[0]["TheoryAnswer"]);
                    }
                    else
                    {
                        OptionA.Checked = false;
                        OptionB.Checked = false;
                        OptionC.Checked = false;
                        OptionD.Checked = false;
                        TxtTheory.Clear();
                    }
                }

            }
        }  
        
    }
}
