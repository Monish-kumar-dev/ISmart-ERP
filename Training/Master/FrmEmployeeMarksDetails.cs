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
    public partial class FrmEmployeeMarksDetails : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmEmployeeMarksDetails()
        {
            InitializeComponent();
        }

        private void FrmEmployeeMarksDetails_Load(object sender, EventArgs e)
        {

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

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ProgramName", typeof(string)));
            DtData.Columns.Add(new DataColumn("BatchNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Approval", typeof(int)));
            DtData.Columns.Add(new DataColumn("userID", typeof(string)));
            DtData.Columns.Add(new DataColumn("SystemIP", typeof(string)));
           
            for (int i = 1; i < FlxExam.Rows - 1; i++)
            {
                if (Convert.ToInt32(FlxExam[i, FlxExam.Cols - 1]) == 1)
                {
                    DRow = DtData.NewRow();
                    DRow["ProgramName"] = TxtProgramName.Text;
                    DRow["BatchNo"] = txtbatchno.Text;
                    DRow["EmployeeCode"] = Convert.ToString(FlxExam[i, 0]);
                    DRow["Approval"] = Convert.ToInt32(FlxExam[i, FlxExam.Cols - 1]);
                    DRow["userID"] = MdlAuto.StrUserName;
                    DRow["SystemIP"] = MdlAuto.SystemIP;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }


            DtInsert = BL.EmployeeMarkDetails(TxtProgramName.Text, txtbatchno.Text, "Insert", DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                FlxExam.DataSource = null;
                FlxExam.Rows = 1;
                FlxExam.Rows = 2;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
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
                    case "MarkBatch":
                        SW.SWComSearch("TrainingCallSearch", "MarkBatch", "MarkBatch", TxtProgramName.Text, "", "", "", "", "", "", "", "");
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
                    case "QEvaluationPrograms":
                        TxtProgramName.Text = FrmViewNew.listvar;
                        break;
                    case "MarkBatch":
                          txtbatchno.Text = FrmViewNew.listvar;
                          DataTable Dt = new DataTable();
                          Dt = BL.EmployeeMarkDetails(TxtProgramName.Text, txtbatchno.Text, "Details", new DataTable());
                          if (Dt.Rows.Count > 0)
                          {
                              Flxdetails.DataSource = null;
                              Flxdetails.DataSource = Dt;
                          }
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
                Callsearch("QEvaluationPrograms");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamMark");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtbatchno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MarkBatch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamMark");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnAction_Click(object sender, EventArgs e)
        {
            DataTable Dtr = new DataTable();
            Dtr = BL.EmployeeMarkDetails(TxtProgramName.Text, txtbatchno.Text, "Details", new DataTable());
            if (Dtr.Rows.Count > 0)
            {
                Flxdetails.DataSource = null;
                Flxdetails.DataSource = Dtr;
            }

            DataTable Dt = new DataTable();
            Dt = BL.EmployeeMarkDetails(TxtProgramName.Text, txtbatchno.Text, "Process", new DataTable());
            FlxExam.DataSource = null;
            if (Dt.Rows.Count > 0)
            {
                FlxExam.DataSource = Dt;
                FlxExam.set_ColDataType(FlxExam.Cols - 1, typeof(bool));
                FlxExam.AllowEditing = true;
                FlxExam.AutoSizeCols();
                for (int i = 0; i < FlxExam.Cols; i++)
                {
                    if (i == FlxExam.Cols - 1)
                    {
                        FlxExam.ColumnCollection[i].AllowEditing = true;
                    }
                    else
                    {
                        FlxExam.ColumnCollection[i].AllowEditing = false;
                    }
                }
            }
        }

        private void TxtProgramName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("QEvaluationPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamMark");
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
                    Callsearch("QEvaluationPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamMark");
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
            lblskilhlp.Visible = true;
        }

        private void TxtProgramName_Leave(object sender, EventArgs e)
        {
            lblskilhlp.Visible = false;
        }

        private void txtbatchno_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MarkBatch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamMark");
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

        private void txtbatchno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MarkBatch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExamMark");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtbatchno_Enter(object sender, EventArgs e)
        {
            label3.Visible = true;
        }

        private void txtbatchno_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    FlxExam.Rows = 1;
                    FlxExam.Rows = 2;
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

        private void c1FlexGridClassic1_Click(object sender, EventArgs e)
        {

        }
    }
}
