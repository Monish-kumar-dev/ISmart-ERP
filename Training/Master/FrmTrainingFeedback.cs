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
    public partial class FrmTrainingFeedback : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmTrainingFeedback()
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
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlxTrainer))
                    {
                        if (SW.SWFlxGridValidate(flxContent))
                        {
                            if (SW.SWFlxGridValidate(FlxFacility))
                            {
                                if (SW.SWFlxGridValidate(FlxOverall))
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                }
                            }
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
            DtData.Columns.Add(new DataColumn("Dimension", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rating", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("Flag", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < FlxTrainer.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                DRow["Dimension"] = Convert.ToString(FlxTrainer[i + 1, 1]);
                DRow["Rating"] = Convert.ToString(FlxTrainer[i + 1, 2]);
                DRow["Remarks"] = Convert.ToString(FlxTrainer[i + 1, 3]);
                DRow["Flag"] = "TRAINER";
                DRow["SlNo"] = Convert.ToInt64(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            for (int i = 0; i < flxContent.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                DRow["Dimension"] = Convert.ToString(flxContent[i + 1, 1]);
                DRow["Rating"] = Convert.ToString(flxContent[i + 1, 2]);
                DRow["Remarks"] = Convert.ToString(flxContent[i + 1, 3]);
                DRow["Flag"] = "CONTENT";
                DRow["SlNo"] = Convert.ToInt64(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            for (int i = 0; i < FlxFacility.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                DRow["Dimension"] = Convert.ToString(FlxFacility[i + 1, 1]);
                DRow["Rating"] = Convert.ToString(FlxFacility[i + 1, 2]);
                DRow["Remarks"] = Convert.ToString(FlxFacility[i + 1, 3]);
                DRow["Flag"] = "FACILITY";
                DRow["SlNo"] = Convert.ToInt64(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            for (int i = 0; i < FlxOverall.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                DRow["Dimension"] = Convert.ToString(FlxOverall[i + 1, 1]);
                DRow["Rating"] = Convert.ToString(FlxOverall[i + 1, 2]);
                DRow["Remarks"] = Convert.ToString(FlxOverall[i + 1, 3]);
                DRow["Flag"] = "OVERALL";
                DRow["SlNo"] = Convert.ToInt64(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.InsertTrainingFeedback(TxtEntryNo.Text + "/" + TxtAccyear.Text, DTPEnt.Text, TxtAccyear.Text, _intIncNo.ToString(),TxtPrgmName.Text,TxtVenue.Text,TxtFacCode.Text,TxtEmpCode.Text,DtAllocate, MdlAuto.StrUserName, FlagType,TxtAdditionalFeedback.Text,TxtBatchNo.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlxTrainer.Rows.Count = 1;
                FlxTrainer.Rows.Count = 2;
                flxContent.Rows.Count = 1;
                flxContent.Rows.Count = 2;
                FlxFacility.Rows.Count = 1;
                FlxFacility.Rows.Count = 2;
                FlxOverall.Rows.Count = 1;
                FlxOverall.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Training Feedback");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                TxtAdditionalFeedback.Clear();
                FlxTrainer.Cols[2].Editor = textBox1;
                flxContent.Cols[2].Editor = textBox1;
                FlxFacility.Cols[2].Editor = textBox1;
                FlxOverall.Cols[2].Editor = textBox1;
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
            FlxParticipants.Rows.Count = 1;
            Filldt = BL.selectTrainingFeedback("Fill", "", "",DTP1.Text,DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["CourseTitle"]);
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
                    _intIncNo = SW.SWGetMaxCode1("Tbl_TrainingFeedbackHD", "IncNo", "1", "1", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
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
                    case "CourseTitle":
                        SW.SWComSearch("TrainingCallSearch", "CourseTitle", "CourseTitle", TxtEmpCode.Text, TxtBatchNo.Text, "", "", "", "", "", "", "");
                        break;
                    case "Facilitator":
                        SW.SWComSearch("TrainingCallSearch", "Faculty", "Facilitator", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Employee":
                        SW.SWComSearch("TrainingCallSearch", "FeedbackEmployee", "Employee", "", "", "", "", "", "", "", "", "");
                        break;
                    case "TrainingFeedbackEntry":
                        SW.SWComSearch("TrainingCallSearch", "TrainingFeedbackEntry", "TrainingFeedbackEntry", "", "", "", "", "", "", "", "", "");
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
                    case "CourseTitle":
                        TxtPrgmName.Text = FrmViewNew.listvar;
                        TxtVenue.Text = FrmViewNew.ListSubVar1;
                        FlxTrainer.Rows.Count = 1;
                        flxContent.Rows.Count = 1;
                        FlxFacility.Rows.Count = 1;
                        FlxOverall.Rows.Count = 1;
                        DataTable dt = new DataTable();
                        dt = BL.selectTrainingFeedback("Dimension", "", "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                if (Convert.ToString(dt.Rows[i]["Type"]) == "TRAINER")
                                {
                                    FlxTrainer.Rows.Count += 1;
                                    FlxTrainer[FlxTrainer.Rows.Count - 1, 1] = dt.Rows[i]["Dimension"];
                                }
                                else if (Convert.ToString(dt.Rows[i]["Type"]) == "FACILITY")
                                {
                                    FlxFacility.Rows.Count += 1;
                                    FlxFacility[FlxFacility.Rows.Count - 1, 1] = dt.Rows[i]["Dimension"];
                                }
                                else if (Convert.ToString(dt.Rows[i]["Type"]) == "CONTENT")
                                {
                                    flxContent.Rows.Count += 1;
                                    flxContent[flxContent.Rows.Count - 1, 1] = dt.Rows[i]["Dimension"];
                                }
                                else if (Convert.ToString(dt.Rows[i]["Type"]) == "OVERALL")
                                {
                                    FlxOverall.Rows.Count += 1;
                                    FlxOverall[FlxOverall.Rows.Count - 1, 1] = dt.Rows[i]["Dimension"];
                                }
                            }
                        }
                        SW.SWRowHeaderNocomp(FlxTrainer);
                        SW.SWRowHeaderNocomp(flxContent);
                        SW.SWRowHeaderNocomp(FlxOverall);
                        SW.SWRowHeaderNocomp(FlxFacility);
                        
                        
                        //FlxTrainer.Rows.Count = 7;
                        //flxContent.Rows.Count = 6;
                        //FlxFacility.Rows.Count = 4;
                        //FlxOverall.Rows.Count = 3;

                        //FlxTrainer[1, 1] = "To What extent did the trainer clarify the objectives of the module? ";
                        //FlxTrainer[2, 1] = "How do you rate the trainer's level of interaction? ";
                        //FlxTrainer[3, 1] = "To what extent did the trainer satisfactorily answer your questions? ";
                        //FlxTrainer[4, 1] = "Was the trainer able to help you learn through activities and exercises? ";
                        //FlxTrainer[5, 1] = "Did you find the trainer's pace of conducting the session comfortable for learning? ";
                        //FlxTrainer[6, 1] = "How do your rate the overall  ability of the trainer? ";


                        //FlxTrainer[1, 0] = "1";
                        //FlxTrainer[2, 0] = "2";
                        //FlxTrainer[3, 0] = "3";
                        //FlxTrainer[4, 0] = "4";
                        //FlxTrainer[5, 0] = "5";
                        //FlxTrainer[6, 0] = "6";


                        //flxContent[1, 1] = "Did you find the content relevant to your job ? ";
                        //flxContent[2, 1] = "To what extent can you utilize the learning from this module? ";
                        //flxContent[3, 1] = "To what extent was the content appropriate to your individual needs? ";
                        //flxContent[4, 1] = "Was the content clear & organised logically ? ";
                        //flxContent[5, 1] = "How did the program flow? ";

                        //flxContent[1, 0] = "7";
                        //flxContent[2, 0] = "8";
                        //flxContent[3, 0] = "9";
                        //flxContent[4, 0] = "10";
                        //flxContent[5, 0] = "11";

                        //FlxFacility[1, 1] = "Was the training venue comfortable? ";
                        //FlxFacility[2, 1] = "To what extent was technology effectively used to facilitate learning?";
                        //FlxFacility[3, 1] = "were the service breaks adequate and managed effectively?";

                        //FlxFacility[1, 0] = "12";
                        //FlxFacility[2, 0] = "13";
                        //FlxFacility[3, 0] = "14";

                        //FlxOverall[1, 1] = "To what extent would you recommend others with similar needs to your own to attend this module?";
                        //FlxOverall[2, 1] = "How do your rate the overall session? ";

                        //FlxOverall[1, 0] = "15";
                        //FlxOverall[2, 0] = "16";

                        break;
                    case "Facilitator":
                        TxtFacCode.Text = FrmViewNew.listvar;
                        TxtFacilitatorName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Employee":
                        TxtEmpCode.Text = FrmViewNew.listvar;
                        TxtEmployeeName.Text = FrmViewNew.ListSubVar;
                        TxtBatchNo.Text = FrmViewNew.ListSubVar1;
                        break;
                    case "TrainingFeedbackEntry":
                        TxtSEntryNo.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTrainingFeedback_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Training Feedback");
            CodeGen();
            DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            FlxTrainer.Cols[2].Editor = textBox1;
            flxContent.Cols[2].Editor = textBox1;
            FlxFacility.Cols[2].Editor = textBox1;
            FlxOverall.Cols[2].Editor = textBox1;
        }

        private void TxtPrgmName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CourseTitle");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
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
                    Callsearch("CourseTitle");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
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
                    Callsearch("CourseTitle");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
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

        private void TxtFacilitatorName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Facilitator");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFacilitatorName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Facilitator");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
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

        private void TxtFacilitatorName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Facilitator");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFacilitatorName_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtFacilitatorName_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }


        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Training", "Training FeedBack");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlxTrainer.Rows.Count = 1;
                    FlxTrainer.Rows.Count = 2;
                    flxContent.Rows.Count = 1;
                    flxContent.Rows.Count = 2;
                    FlxFacility.Rows.Count = 1;
                    FlxFacility.Rows.Count = 2;
                    FlxOverall.Rows.Count = 1;
                    FlxOverall.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    TxtAdditionalFeedback.Clear();
                    FlxTrainer.Cols[2].Editor = textBox1;
                    flxContent.Cols[2].Editor = textBox1;
                    FlxFacility.Cols[2].Editor = textBox1;
                    FlxOverall.Cols[2].Editor = textBox1;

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

        private void TbCntrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCntrl.SelectedTab.Text == "Edit")
                {
                    FlxParticipants.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                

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

        private void FlxTrainer_TextChanged(object sender, EventArgs e)
        {
            //FlxTrainer_KeyPress(sender, null);
        }

        private void FlxTrainer_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlxTrainer.ColSel == 2)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number <= 5)
                    {
                        //in range
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            if (FlxTrainer.Row >= 1)
            {
                int selectedRow = FlxTrainer.Row;
                int SelectedCol = FlxOverall.Col;
                if (e.KeyChar == Convert.ToChar(Keys.Enter))
                {
                    if (selectedRow != FlxTrainer.Rows.Count - 1)
                    {
                        FlxTrainer.Select(selectedRow + 1,2, true);
                    }
                }
            }
        }

        private void flxContent_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (flxContent.ColSel == 2)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number <= 5)
                    {
                        //in range
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            if (flxContent.Row >= 1)
            {
                int selectedRow = flxContent.Row;
                int SelectedCol = FlxOverall.Col;
                if (e.KeyChar == Convert.ToChar(Keys.Enter))
                {
                    if (selectedRow != flxContent.Rows.Count - 1)
                    {
                        flxContent.Select(selectedRow + 1,2, true);
                    }
                }
            }
        }

        private void FlxFacility_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlxFacility.ColSel == 2)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))// && length <= 1)
                {
                    if (number <= 5 )//&& length <= 1)
                    {
                        //in range
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            if (FlxFacility.Row >= 1)
            {
                int selectedRow = FlxFacility.Row;
                int SelectedCol = FlxOverall.Col;
                if (e.KeyChar == Convert.ToChar(Keys.Enter))
                {
                    if (selectedRow != FlxFacility.Rows.Count - 1)
                    {
                        FlxFacility.Select(selectedRow + 1,2, true);
                    }
                }
            }
        }

        private void FlxOverall_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlxOverall.ColSel == 2)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number <= 5)
                    {
                        //in range
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            if (FlxOverall.Row >= 1)
            {
                int selectedRow = FlxOverall.Row;
                int SelectedCol = FlxOverall.Col;
                if (e.KeyChar == Convert.ToChar(Keys.Enter))
                {
                    if (selectedRow != FlxOverall.Rows.Count-1)
                    {
                        FlxOverall.Select(selectedRow + 1,2, true);
                    }
                }
            }
        }

        private void FlxTrainer_KeyPressEdit(object sender, C1.Win.C1FlexGrid.KeyPressEditEventArgs e)
        {
            if (FlxTrainer.ColSel == 2)
            {
                int number;
                int length = e.ToString().Length;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number <= 5)
                    {
                        //in range
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            if (FlxTrainer.Row >= 1)
            {
                int selectedRow = FlxTrainer.Row;
                int SelectedCol = FlxOverall.Col;
                if (e.KeyChar == Convert.ToChar(Keys.Enter))
                {
                    if (selectedRow != FlxTrainer.Rows.Count - 1)
                    {
                        FlxTrainer.Select(selectedRow + 1,2, true);
                    }
                }
            }
            
            
        }

        private void FlxTrainer_KeyDown(object sender, KeyEventArgs e)
        {
            
        }

        private void FlxTrainer_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlxTrainer.Cols[2].Editor = textBox1;
            flxContent.Cols[2].Editor = textBox1;
            FlxFacility.Cols[2].Editor = textBox1;
            FlxOverall.Cols[2].Editor = textBox1;
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
          
            
        }

        private void textBox1_KeyDown(object sender, KeyEventArgs e)
        {
            int ch = e.KeyValue;
            if (ch != 1 || ch != 2 || ch != 3 || ch != 4 || ch != 5)
            {
                e.Handled = true;
                //MessageBox.Show("Your Rating Should be within 5", SW.strCompanyName);
            }
        }

        private void FlxTrainer_EnterCell(object sender, EventArgs e)
        {
        }

        private void FlxTrainer_KeyDownEdit(object sender, C1.Win.C1FlexGrid.KeyEditEventArgs e)
        {
          
        }
        public void DisplayHeaderTable(String FlagType, String ProgramName)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectTrainingFeedback("SelectHd", "", ProgramName, DTP1.Text, DTP2.Text);
                if (DS.Rows.Count > 0)
                {
                    DTPEnt.Text = Convert.ToDateTime(DS.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                    TxtPrgmName.Text = Convert.ToString(DS.Rows[0]["CourseTitle"]);
                    TxtVenue.Text = Convert.ToString(DS.Rows[0]["Venue"]);
                    TxtFacCode.Text = Convert.ToString(DS.Rows[0]["FacilitatorCode"]);
                    TxtFacilitatorName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(DS.Rows[0]["FacilitatorCode"]));
                    TxtEmpCode.Text = Convert.ToString(DS.Rows[0]["EmployeeCode"]);
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(DS.Rows[0]["EmployeeCode"]));
                    TxtAdditionalFeedback.Text = Convert.ToString(DS.Rows[0]["AdditionalFeedback"]);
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

            DataTable DT = new DataTable();
            FlxTrainer.Rows.Count = 1;
            flxContent.Rows.Count = 1;
            FlxFacility.Rows.Count = 1;
            FlxOverall.Rows.Count = 1;
            DT = BL.selectTrainingFeedback("SelectDt", "", ProgramName, DTP1.Text, DTP2.Text);
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                if (Convert.ToString(DT.Rows[i]["Flag"]) == "TRAINER")
                {
                    FlxTrainer.Rows.Add();
                    FlxTrainer[FlxTrainer.Rows.Count - 1, 1] = Convert.ToString(DT.Rows[i]["Dimension"]);
                    FlxTrainer[FlxTrainer.Rows.Count - 1, 2] = Convert.ToString(DT.Rows[i]["Rating"]);
                    FlxTrainer[FlxTrainer.Rows.Count - 1, 3] = Convert.ToString(DT.Rows[i]["Remarks"]);
                }
                else if (Convert.ToString(DT.Rows[i]["Flag"]) == "CONTENT")
                {
                    flxContent.Rows.Add();
                    flxContent[flxContent.Rows.Count - 1, 1] = Convert.ToString(DT.Rows[i]["Dimension"]);
                    flxContent[flxContent.Rows.Count - 1, 2] = Convert.ToString(DT.Rows[i]["Rating"]);
                    flxContent[flxContent.Rows.Count - 1, 3] = Convert.ToString(DT.Rows[i]["Remarks"]);
                }
                else if (Convert.ToString(DT.Rows[i]["Flag"]) == "FACILITY")
                {
                    FlxFacility.Rows.Add();
                    FlxFacility[FlxFacility.Rows.Count - 1, 1] = Convert.ToString(DT.Rows[i]["Dimension"]);
                    FlxFacility[FlxFacility.Rows.Count - 1, 2] = Convert.ToString(DT.Rows[i]["Rating"]);
                    FlxFacility[FlxFacility.Rows.Count - 1, 3] = Convert.ToString(DT.Rows[i]["Remarks"]);
                }
                else if (Convert.ToString(DT.Rows[i]["Flag"]) == "OVERALL")
                {
                    FlxOverall.Rows.Add();
                    FlxOverall[FlxOverall.Rows.Count - 1, 1] = Convert.ToString(DT.Rows[i]["Dimension"]);
                    FlxOverall[FlxOverall.Rows.Count - 1, 2] = Convert.ToString(DT.Rows[i]["Rating"]);
                    FlxOverall[FlxOverall.Rows.Count - 1, 3] = Convert.ToString(DT.Rows[i]["Remarks"]);
                }
            }
            SW.SWRowHeaderNocomp(FlxTrainer);
            SW.SWRowHeaderNocomp(flxContent);
            SW.SWRowHeaderNocomp(FlxFacility);
            SW.SWRowHeaderNocomp(FlxOverall);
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
                                TbCntrl.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Training", "Training Feedback");
                            }
                            else if (FlxParticipants.ColSel == 5)
                            {
                                StrAction = "Delete";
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
                                    FillGrid();
                                    FlxTrainer.Cols[2].Editor = textBox1;
                                    flxContent.Cols[2].Editor = textBox1;
                                    FlxFacility.Cols[2].Editor = textBox1;
                                    FlxOverall.Cols[2].Editor = textBox1;
                                    SW.SetFunctionalrights("Training", "Training Feedback");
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

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TrainingFeedbackEntry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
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
                    Callsearch("TrainingFeedbackEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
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
                    Callsearch("TrainingFeedbackEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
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

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void FlxTrainer_BeforeEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
           
        }

        private void TxtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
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
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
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
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingFeedback");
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
            label8.Visible = true;
        }

        private void TxtEmployeeName_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void flxContent_KeyPressEdit(object sender, C1.Win.C1FlexGrid.KeyPressEditEventArgs e)
        {
            if (flxContent.ColSel == 2)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number <= 5)
                    {
                        //in range
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            if (flxContent.Row >= 1)
            {
                int selectedRow = flxContent.Row;
                int SelectedCol = FlxOverall.Col;
                if (e.KeyChar == Convert.ToChar(Keys.Enter))
                {
                    if (selectedRow != flxContent.Rows.Count - 1)
                    {
                        flxContent.Select(selectedRow + 1,2, true);
                    }
                }
            }
           
        }

        private void FlxFacility_KeyPressEdit(object sender, C1.Win.C1FlexGrid.KeyPressEditEventArgs e)
        {
            
            if (FlxFacility.ColSel == 2)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number) )//&& length <= 1)
                {
                    if (number <= 5 )//&& length <= 1)
                    {
                        //in range
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
                
            }
            if (FlxFacility.Row >= 1)
            {
                int selectedRow = FlxFacility.Row;
                int SelectedCol = FlxOverall.Col;
                if (e.KeyChar == Convert.ToChar(Keys.Enter))
                {
                    if (selectedRow != FlxFacility.Rows.Count - 1)
                    {
                        FlxFacility.Select(selectedRow + 1,2, true);
                    }
                }
            }
        }

        private void FlxOverall_KeyPressEdit(object sender, C1.Win.C1FlexGrid.KeyPressEditEventArgs e)
        {
            if (FlxOverall.ColSel == 2)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number <= 5)
                    {
                        //in range
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            if (FlxOverall.Row >= 1)
            {
                int selectedRow = FlxOverall.Row;
                int SelectedCol = FlxOverall.Col;
                if (e.KeyChar == Convert.ToChar(Keys.Enter))
                {
                    if (selectedRow != FlxOverall.Rows.Count - 1)
                    {
                        FlxOverall.Select(selectedRow + 1,2, true);
                    }
                }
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
            Filldt = BL.selectTrainingFeedback("Get", "", TxtEntryNo.Text, DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["CourseTitle"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxParticipants);
        }

        private void c1FlexGrid1_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {

        }

        private void FlxFacility_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void FlxFacility_Validating(object sender, CancelEventArgs e)
        {
           
        }

        private void FlxFacility_Validated(object sender, EventArgs e)
        {
           
        }

        private void FlxFacility_KeyDown(object sender, KeyEventArgs e)
        {
            
            
        }

        private void flxContent_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlxTrainer.Cols[2].Editor = textBox1;
            flxContent.Cols[2].Editor = textBox1;
            FlxFacility.Cols[2].Editor = textBox1;
            FlxOverall.Cols[2].Editor = textBox1;
        }

        private void FlxFacility_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlxTrainer.Cols[2].Editor = textBox1;
            flxContent.Cols[2].Editor = textBox1;
            FlxFacility.Cols[2].Editor = textBox1;
            FlxOverall.Cols[2].Editor = textBox1;
        }

        private void FlxOverall_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlxTrainer.Cols[2].Editor = textBox1;
            flxContent.Cols[2].Editor = textBox1;
            FlxFacility.Cols[2].Editor = textBox1;
            FlxOverall.Cols[2].Editor = textBox1;
        }
    }
}
