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
    public partial class FrmTrainingAttendanceChange : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmTrainingAttendanceChange()
        {
            InitializeComponent();
        }

        private void BtnChange_Click(object sender, EventArgs e)
        {
            if (SW.ValidateForm(this))
            {
                SW.SetFunctionalrights("Training", "Training Attendance Change");
                FrmTrainingAttendance ProductionItem = new FrmTrainingAttendance(TxtBatch.Text, TxtProgramName.Text);
                ProductionItem.BringToFront();
                ProductionItem.StartPosition = FormStartPosition.CenterScreen;
                ProductionItem.Show();
                ProductionItem.BringToFront();
            }
        }

        private void FrmTrainingAttendanceChange_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Exam Login");
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ExamQuestions":
                        SW.SWComSearch("TrainingCallSearch", "ExamQuestions", "ExamQuestions", TxtEmpCode.Text, TxtbatchNo.Text, "", "", "", "", "", "", "");
                        break;
                    case "AttendanceChangeEmployee":
                        SW.SWComSearch("TrainingCallSearch", "AttendanceChangeEmployee", "AttendanceChangeEmployee", TxtBatch.Text, "", "", "", "", "", "", "", "");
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
                    case "ExamQuestions":
                        TxtBatch.Text = FrmViewNew.listvar;
                        break;
                    case "AttendanceChangeEmployee":
                        TxtProgramName.Text = FrmViewNew.listvar;
                        TxtBatch.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProgramName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ExamQuestions");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamLogin");
                FrmV.Show(this);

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
                    Callsearch("ExamQuestions");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamLogin");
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

        private void TxtProgramName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ExamQuestions");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamLogin");
                    FrmV.Show(this);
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

        }

        private void TxtProgramName_Leave(object sender, EventArgs e)
        {

        }

        private void TxtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ExamEmployee");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamLogin");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ExamEmployee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamLogin");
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

        private void TxtEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ExamEmployee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamLogin");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeName_Enter(object sender, EventArgs e)
        {

        }

        private void TxtEmployeeName_Leave(object sender, EventArgs e)
        {

        }

        private void Btncl_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Exam Login");
            this.Close();
        }

        private void TxtProgramName_TextChanged(object sender, EventArgs e)
        {

        }
    }
}
