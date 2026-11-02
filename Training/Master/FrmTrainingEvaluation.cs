using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmTrainingEvaluation : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        int Rowcount = 0;
        public FrmTrainingEvaluation()
        {
            InitializeComponent();
        }

        private void FrmTrainingEvaluation_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Training Evaluation");
            CodeGen();
            DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            Process();
        }
        private void Process()
        {
            C1flexEvaluation.Rows = 1;
            C1flexEvaluation.Cols = 3;
            C1flexEvaluation.AllowEditing = true;
            C1flexEvaluation.ColumnCollection[0].AllowEditing = false;
            C1flexEvaluation.ColumnCollection[1].AllowEditing = true;
            C1flexEvaluation.ColumnCollection[2].AllowEditing = true;
            C1flexEvaluation.ColumnCollection[2].Editor = textBox1;
            C1flexEvaluation.set_RowHeight(0, 40);
            C1flexEvaluation[0, 1] = "Please evaluate on a scale of 1 to 10";
            C1flexEvaluation[0,2]="Large Extent: 9 & above To an extent: 8 Marginally:7 Rarely:6 Negligible: 5 & below";
            //C1flexEvaluation.set_RowHeight(0, 100);
            //C1flexEvaluation.set_ColWidth(2,60);
            DataTable dt = new DataTable();
            dt = BL.selectTrainingEvaluation("ProgramDetails", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    C1flexEvaluation.Rows += 1;
                    if (i == 0)
                    {
                        C1flexEvaluation[C1flexEvaluation.Rows - 1, 2] = "1-10";
                    }
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = Convert.ToString(dt.Rows[i]["type"]);
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 0] = Convert.ToString(dt.Rows[i]["Slno"]);
                    C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, Color.Silver);
                    C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, true);
                    DataTable dtData = new DataTable();
                    dtData = BL.selectTrainingEvaluation("DimensionDetails", Convert.ToString(dt.Rows[i]["type"]), "", "", "");
                    for (int j = 0; j < dtData.Rows.Count; j++)
                    {
                        C1flexEvaluation.Rows += 1;
                        C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = Convert.ToString(dtData.Rows[j]["Dimension"]);
                        C1flexEvaluation[C1flexEvaluation.Rows - 1, 0] = Convert.ToString(dtData.Rows[j]["Slno"]);
                    }
                }
            }
            C1flexEvaluation.Rows += 1;
            C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = "Total";
            Rowcount = C1flexEvaluation.Rows - 1;
            C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, true);
            DataTable dtslno = new DataTable();
            dtslno = BL.selectTrainingEvaluation("Maxslno", "", "", "", "");
            if (dtslno.Rows.Count > 0)
            {
                C1flexEvaluation[C1flexEvaluation.Rows - 1, 2] = "  /" + Convert.ToString(dtslno.Rows[0]["slno"]);
            }
            C1flexEvaluation.Rows += 1;
            C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = "Description";
            C1flexEvaluation[C1flexEvaluation.Rows - 1, 0] = "III";
            C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, Color.Silver);
            C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, true);
            C1flexEvaluation.Rows += 3;
            C1flexEvaluation[C1flexEvaluation.Rows - 3, 0] = "1";
            C1flexEvaluation[C1flexEvaluation.Rows - 3, 1] = "What changes in the employee's knowledge/ skill do you see?";
            C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 3, C1flexEvaluation.Cols - 1, true);
            C1flexEvaluation.Rows += 3;
            C1flexEvaluation[C1flexEvaluation.Rows - 3, 0] = "2";
            C1flexEvaluation[C1flexEvaluation.Rows - 3, 1] = "What are the improvements in overall performance indicators of the Department?";
            C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 3, C1flexEvaluation.Cols - 1, true);
            C1flexEvaluation.Rows += 3;
            C1flexEvaluation[C1flexEvaluation.Rows - 3, 0] = "3";
            C1flexEvaluation[C1flexEvaluation.Rows - 3, 1] = "Any other remarks.";
            C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 3, C1flexEvaluation.Cols - 1, true);
            C1flexEvaluation.AutoSizeCols();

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
            DtData.Columns.Add(new DataColumn("Dimension", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rating", typeof(string)));
            DtData.Columns.Add(new DataColumn("Dslno", typeof(string)));
            DtData.Columns.Add(new DataColumn("Slno", typeof(int)));
            DtData.Columns.Add(new DataColumn("Flag", typeof(int)));

            for (int i = 1; i < C1flexEvaluation.Rows; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                DRow["Dimension"] = Convert.ToString(C1flexEvaluation[i, 1]);
                DRow["Rating"] = Convert.ToString(C1flexEvaluation[i , 2]);
                DRow["Dslno"] = Convert.ToString(C1flexEvaluation[i, 0]);
                DRow["Slno"] = Convert.ToInt64(i + 1);
                if (C1flexEvaluation.GetCellStyle(i, 0) != null)
                {
                    if (C1flexEvaluation.GetCellStyle(i, 0).BackColor == Color.Silver)
                    {
                        DRow["Flag"] = 1;
                    }
                }
                else if (Convert.ToString(C1flexEvaluation[i, 1]) == "TOTAL")
                {
                    DRow["Flag"] = 1;
                }
                else
                {
                    DRow["Flag"] = 0;
                }
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.InsertTrainingEvaluation(TxtEntryNo.Text + "/" + TxtAccyear.Text, DTPEnt.Text, TxtAccyear.Text, _intIncNo.ToString(), TxtPrgmName.Text, TxtFaculty.Text, TxtHod.Text,TxtEmpCode.Text,DtAllocate, MdlAuto.StrUserName, FlagType,TxtBatchNo.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                C1flexEvaluation.Rows = 1;
                C1flexEvaluation.Rows = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Training Evaluation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
                {
                    DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                Process();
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
            Filldt = BL.selectTrainingEvaluation("Fill", "", "", DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["Program"]);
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
                    _intIncNo = SW.SWGetMaxCode1("Tbl_TrainingEvaluationHD", "IncNo", "1", "1", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
                    TxtEntryNo.Text =  Convert.ToString(String.Format("{0:D5}", _intIncNo));
                   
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
                    case "EvaluationPrograms":
                        SW.SWComSearch("TrainingCallSearch", "EvaluationPrograms", "EvaluationPrograms", "", "", "", "", "", "", "", "", "");
                        break;
                    case "EvaluationEmployee":
                        SW.SWComSearch("TrainingCallSearch", "EvaluationEmployee", "EvaluationEmployee", TxtPrgmName.Text, "", "", "", "", "", "", "", "");
                        break;
                    case "EvaluationEntry":
                        SW.SWComSearch("TrainingCallSearch", "EvaluationEntry", "EvaluationEntry", DTP1.Text, DTP2.Text, "", "", "", "", "", "", "");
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
                    case "EvaluationPrograms":
                        TxtPrgmName.Text = FrmViewNew.listvar;
                        break;
                    case "EvaluationEmployee":
                        TxtEmpCode.Text = FrmViewNew.listvar;
                        TxtEmployeeName.Text = FrmViewNew.ListSubVar;
                        TxtBatchNo.Text = FrmViewNew.ListSubVar1;
                        break;
                    case "EvaluationEntry":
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
                    SW.SetFunctionalrights("Training", "Training Evaluation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    C1flexEvaluation.Rows = 1;
                    C1flexEvaluation.Rows = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    Process();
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

        private void TbEvaluation_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbEvaluation.SelectedTab.Text == "Edit")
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
            Filldt = BL.selectTrainingEvaluation("Get",TxtSEntryNo.Text,"" , DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["Program"]);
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
                DS = BL.selectTrainingEvaluation("SelectHd", ProgramName, "", DTP1.Text, DTP2.Text);
                if (DS.Rows.Count > 0)
                {
                    DTPEnt.Text = Convert.ToDateTime(DS.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                    TxtPrgmName.Text = Convert.ToString(DS.Rows[0]["Program"]);
                    TxtAccyear.Text = Convert.ToString(DS.Rows[0]["AccountYear"]);
                    TxtFaculty.Text = Convert.ToString(DS.Rows[0]["Faculty"]);
                    TxtHod.Text = Convert.ToString(DS.Rows[0]["HOD"]);
                    TxtEmpCode.Text = Convert.ToString(DS.Rows[0]["EmployeeCode"]);
                    TxtBatchNo.Text = Convert.ToString(DS.Rows[0]["BatchNo"]);
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(DS.Rows[0]["EmployeeCode"]));
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String FlagType, String ProgramName)
        {

            C1flexEvaluation.Rows = 1;
            C1flexEvaluation.Cols = 3;
            C1flexEvaluation.AllowEditing = true;
            C1flexEvaluation.ColumnCollection[0].AllowEditing = false;
            C1flexEvaluation.ColumnCollection[1].AllowEditing = true;
            C1flexEvaluation.ColumnCollection[2].AllowEditing = true;
            C1flexEvaluation.ColumnCollection[2].Editor = textBox1;
            C1flexEvaluation.set_RowHeight(0, 40);
            C1flexEvaluation[0, 1] = "Please evaluate on a scale of 1 to 10";
            C1flexEvaluation[0, 2] = "Large Extent: 9 & above To an extent: 8 Marginally:7 Rarely:6 Negligible: 5 & below";
            //C1flexEvaluation.set_RowHeight(0, 100);
            //C1flexEvaluation.set_ColWidth(2,60);
            DataTable dt = new DataTable();
            dt = BL.selectTrainingEvaluation("ProgramDetails", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    C1flexEvaluation.Rows += 1;
                    if (i == 0)
                    {
                        C1flexEvaluation[C1flexEvaluation.Rows - 1, 2] = "1-10";
                    }
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = Convert.ToString(dt.Rows[i]["type"]);
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 0] = Convert.ToString(dt.Rows[i]["Slno"]);
                    C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, Color.Silver);
                    C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, true);
                    DataTable dtData = new DataTable();
                    dtData = BL.selectTrainingEvaluation("DimensionDetails", Convert.ToString(dt.Rows[i]["type"]), "", "", "");
                    for (int j = 0; j < dtData.Rows.Count; j++)
                    {
                        C1flexEvaluation.Rows += 1;
                        C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = Convert.ToString(dtData.Rows[j]["Dimension"]);
                        C1flexEvaluation[C1flexEvaluation.Rows - 1, 0] = Convert.ToString(dtData.Rows[j]["Slno"]);
                    }
                }
            }
            DataTable dtdata = new DataTable();
            dtdata = BL.selectTrainingEvaluation("SelectDtdata", ProgramName, "", "", "");
            if (dt.Rows.Count > 0)
            {
                C1flexEvaluation.Rows += 1;
                C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = "Total";
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, true);
                DataTable dtslno = new DataTable();
                dtslno = BL.selectTrainingEvaluation("Maxslno", "", "", "", "");
                if (dtslno.Rows.Count > 0)
                {
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 2] = "  /" + Convert.ToString(dtslno.Rows[0]["slno"]);
                }
                C1flexEvaluation.Rows += 1;
                C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = "Description";
                C1flexEvaluation[C1flexEvaluation.Rows - 1, 0] = "III";
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, Color.Silver);
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, true);
                C1flexEvaluation.Rows += 3;
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 0] = "1";
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 1] = Convert.ToString(dtdata.Rows[0]["dimension"]);
                C1flexEvaluation[C1flexEvaluation.Rows - 2, 1] = Convert.ToString(dtdata.Rows[1]["dimension"]);
                C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = Convert.ToString(dtdata.Rows[2]["dimension"]);
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 3, C1flexEvaluation.Cols - 1, true);
                C1flexEvaluation.Rows += 3;
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 0] = "2";
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 1] = Convert.ToString(dtdata.Rows[3]["dimension"]);
                C1flexEvaluation[C1flexEvaluation.Rows - 2, 1] = Convert.ToString(dtdata.Rows[4]["dimension"]);
                C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = Convert.ToString(dtdata.Rows[5]["dimension"]);
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 3, C1flexEvaluation.Cols - 1, true);
                C1flexEvaluation.Rows += 3;
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 0] = "3";
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 1] = Convert.ToString(dtdata.Rows[6]["dimension"]); 
                C1flexEvaluation[C1flexEvaluation.Rows - 2, 1] = Convert.ToString(dtdata.Rows[7]["dimension"]);

                if (dtdata.Rows.Count >= 8)
                {
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = Convert.ToString(dtdata.Rows[8]["dimension"]);
                }
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 3, C1flexEvaluation.Cols - 1, true);
                C1flexEvaluation.AutoSizeCols();
            }
            else
            {
                C1flexEvaluation.Rows += 1;
                C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = "Total";
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, true);
                DataTable dtslno = new DataTable();
                dtslno = BL.selectTrainingEvaluation("Maxslno", "", "", "", "");
                if (dtslno.Rows.Count > 0)
                {
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 2] = "  /" + Convert.ToString(dtslno.Rows[0]["slno"]);
                }
                C1flexEvaluation.Rows += 1;
                C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = "Description";
                C1flexEvaluation[C1flexEvaluation.Rows - 1, 0] = "III";
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, Color.Silver);
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 1, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, true);
                C1flexEvaluation.Rows += 3;
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 0] = "1";
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 1] = "What changes in the employee's knowledge/ skill do you see?";
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 3, C1flexEvaluation.Cols - 1, true);
                C1flexEvaluation.Rows += 3;
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 0] = "2";
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 1] = "What are the improvements in overall performance indicators of the Department?";
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 3, C1flexEvaluation.Cols - 1, true);
                C1flexEvaluation.Rows += 3;
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 0] = "3";
                C1flexEvaluation[C1flexEvaluation.Rows - 3, 1] = "Any other remarks.";
                C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 3, C1flexEvaluation.Cols - 1, true);
                C1flexEvaluation.AutoSizeCols();
            }


            DataTable Filldt = new DataTable();
            Filldt = BL.selectTrainingEvaluation("Selectdt", ProgramName, "", "", "");
            if (Filldt.Rows.Count > 0)
            {
                for (int j = 2; j < C1flexEvaluation.Rows; j++)
                {

                    var Results = from row in Filldt.AsEnumerable()
                                  where ((row.Field<String>("Dimension") == Convert.ToString(C1flexEvaluation[j, 1])))
                                  select row;
                    DataTable found = new DataTable();
                    if (Results.Any())
                    {
                        found = Results.CopyToDataTable();
                    }
                    if (found.Rows.Count > 0)
                    {
                        C1flexEvaluation[j, 2] = Convert.ToString(found.Rows[0]["Rating"]);
                    }
                }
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
                                string sp = (Convert.ToString(FlxParticipants[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0];
                                DisplayHeaderTable("SelectHd", Convert.ToString(FlxParticipants[selectedRow, 1]));
                                DisplayDtTable("SelectDt", Convert.ToString(FlxParticipants[selectedRow, 1]));
                                FlexTotal();
                                TbEvaluation.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Training", "Training Evaluation");
                            }
                            else if (FlxParticipants.ColSel == 5)
                            {
                                StrAction = "Delete";
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteTrainingEvaluation("Delete", Convert.ToString(FlxParticipants[selectedRow, 1]), "", DTP1.Text, DTP2.Text);
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FlxParticipants.Rows.Count = 1;
                                    FlxParticipants.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    SW.SetFunctionalrights("Training", "Training Evaluation");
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

        private void TxtPrgmName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EvaluationPrograms");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingEvaluation");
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
                    Callsearch("EvaluationPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingEvaluation");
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
                    Callsearch("EvaluationPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingEvaluation");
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

        private void TxtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EvaluationEmployee");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingEvaluation");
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
                    Callsearch("EvaluationEmployee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingEvaluation");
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
                    Callsearch("EvaluationEmployee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingEvaluation");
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

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EvaluationEntry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingEvaluation");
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
                    Callsearch("EvaluationEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingEvaluation");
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
                    Callsearch("EvaluationEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingEvaluation");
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

        private void C1flexEvaluation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (C1flexEvaluation.ColSel != 0 || C1flexEvaluation.ColSel != 1)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number <= 10)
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
        }

        private void C1flexEvaluation_KeyPressEdit(object sender, C1.Win.C1FlexGrid.KeyPressEditEventArgs e)
        {
            if (C1flexEvaluation.ColSel != 0 || C1flexEvaluation.ColSel != 1)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number <= 10)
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
        }

        private void C1flexEvaluation_Validated(object sender, EventArgs e)
        {
            FlexTotal();
        }

        private void C1flexEvaluation_Validating(object sender, CancelEventArgs e)
        {
            FlexTotal(); 
        }
        private void FlexTotal()
        {
            if (C1flexEvaluation.Rows > 2)
            {
                Double total = 0;
                int k = 0;
                for (int i = 1; i < Rowcount; i++)
                {
                    int j = 0;
                    k += 10;
                    if (C1flexEvaluation.GetCellStyle(i, 0) != null)
                    {
                        if (C1flexEvaluation.GetCellStyle(i, 0).BackColor == Color.Silver)
                        {
                            j = i;
                            k = k - 10;
                        }
                    }
                    if (i != j)
                    {
                        if (Convert.ToString(C1flexEvaluation[i, 2]) != "")
                        {
                            total += Convert.ToDouble(C1flexEvaluation[i, 2]);
                        }
                    }

                }
                C1flexEvaluation[Rowcount, 2] = Convert.ToString(total) + "/" + k;
            }
        }

        private void C1flexEvaluation_LeaveCell(object sender, EventArgs e)
        {
            FlexTotal();
        }
    }
}
