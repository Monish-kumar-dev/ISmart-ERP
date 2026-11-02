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
    public partial class FrmOperatorSkillAssesment : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmOperatorSkillAssesment()
        {
            InitializeComponent();
        }

        private void FrmOperatorSkillAssesment_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Operator Skill Assessment");
            CodeGen();
            DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            Data();
        }
        private void Data()
        {
            C1flexData.Rows = 1;
            C1flexData.Rows = 5;
            C1flexData[C1flexData.Rows - 4, 1] = "i) <80% Promote next level";
            C1flexData[C1flexData.Rows - 3, 1] = "ii) 60% - 80% fix on the same level";
            C1flexData[C1flexData.Rows - 2, 1] = "iii) 60% - 80% fix (X-1) level";
            C1flexData[C1flexData.Rows - 1, 1] = "iv) <50% Do the Evaluation again after training";
        }
        private void Process()
        {
            C1flexEvaluation.Rows = 1;
            C1flexEvaluation.Rows = 9;
            C1flexEvaluation.Cols = 2;
            C1flexEvaluation[0, 0] = "SL.No";
            C1flexEvaluation[0, 1] = "Status";



            C1flexEvaluation[1, 0] = "1";
            C1flexEvaluation[1, 1] = "Self Evaluation Level";
            C1flexEvaluation[2, 0] = "2";
            C1flexEvaluation[2, 1] = "Theory Examination Marks(actual)";
            C1flexEvaluation[3, 0] = "3";
            C1flexEvaluation[3, 1] = "Cell Leader Evaluation Marks(actual)";
            C1flexEvaluation[4, 0] = "4";
            C1flexEvaluation[4, 1] = "Theory Examination Marks(40%)";
            C1flexEvaluation[5, 0] = "5";
            C1flexEvaluation[5, 1] = "Cell Leader Evaluation Marks(60%)";
            C1flexEvaluation[6, 0] = "Total Marks(100%)";
            C1flexEvaluation[6, 1] = "Total Marks(100%)";
            C1flexEvaluation[7, 0] = "";
            C1flexEvaluation[7, 1] = "";

            C1flexEvaluation[8, 0] = "Skill Level After Evaluation";
            C1flexEvaluation[8, 1] = "Skill Level After Evaluation";

            C1flexEvaluation.AllowMerging = AllowMergingEnum.Free;
            DataTable dtData = new DataTable();
            dtData = BL.selectSkillAssessment("Process", "", "", "", "");
            if (dtData.Rows.Count > 0)
            {
                for (int i = 0; i < dtData.Rows.Count; i++)
                {
                    C1flexEvaluation.Cols += 1;
                    C1flexEvaluation[0, C1flexEvaluation.Cols - 1] = Convert.ToString(dtData.Rows[i]["Operation"]);
                }
            }
            DataSet Data = new DataSet();
            Data = BL.selectSkillAssessment1("GridData", "", TxtEmpCode.Text, "", "");
            if (Data.Tables[0].Rows.Count > 0)
            {
                if (C1flexEvaluation.Cols > 0)
                {
                    if (C1flexEvaluation.Rows > 0)
                    {
                        for (int m = 2; m < C1flexEvaluation.Cols; m++)
                        {
                            var Results = from Row in Data.Tables[0].AsEnumerable()
                                          where Row.Field<string>("Operation") == Convert.ToString(C1flexEvaluation[0, m])
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                C1flexEvaluation[1, m] = Convert.ToString(Found1.Rows[0]["Level"]);
                            }
                        }

                    }
                }
            }
            if (Data.Tables[1].Rows.Count > 0)
            {
                if (C1flexEvaluation.Cols > 0)
                {
                    if (C1flexEvaluation.Rows > 0)
                    {
                        for (int m = 2; m < C1flexEvaluation.Cols; m++)
                        {
                            var Results = from Row in Data.Tables[1].AsEnumerable()
                                          where Row.Field<string>("Program") == Convert.ToString(C1flexEvaluation[0, m])
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                C1flexEvaluation[2, m] = Convert.ToString(Found1.Rows[0]["Mark"]);
                            }
                        }

                    }
                }
            }
            if (Data.Tables[2].Rows.Count > 0)
            {
                if (C1flexEvaluation.Cols > 0)
                {
                    if (C1flexEvaluation.Rows > 0)
                    {
                        for (int m = 2; m < C1flexEvaluation.Cols; m++)
                        {
                            var Results = from Row in Data.Tables[2].AsEnumerable()
                                          where Row.Field<string>("Operations") == Convert.ToString(C1flexEvaluation[0, m])
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                C1flexEvaluation[3, m] = Convert.ToString(Found1.Rows[0]["value"]);
                            }
                        }

                    }
                }
            }
            if (Data.Tables[3].Rows.Count > 0)
            {
                if (C1flexEvaluation.Cols > 0)
                {
                    if (C1flexEvaluation.Rows > 0)
                    {
                        for (int m = 2; m < C1flexEvaluation.Cols; m++)
                        {
                            var Results = from Row in Data.Tables[3].AsEnumerable()
                                          where Row.Field<string>("Program") == Convert.ToString(C1flexEvaluation[0, m])
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                C1flexEvaluation[4, m] = Convert.ToString(Found1.Rows[0]["Mark"]);
                            }
                        }

                    }
                }
            }
            if (Data.Tables[4].Rows.Count > 0)
            {
                if (C1flexEvaluation.Cols > 0)
                {
                    if (C1flexEvaluation.Rows > 0)
                    {
                        for (int m = 2; m < C1flexEvaluation.Cols; m++)
                        {
                            var Results = from Row in Data.Tables[4].AsEnumerable()
                                          where Row.Field<string>("Operations") == Convert.ToString(C1flexEvaluation[0, m])
                                          select Row;
                            DataTable Found1 = new DataTable();
                            if (Results.Any())
                            {
                                Found1 = Results.CopyToDataTable();
                            }
                            if (Found1.Rows.Count > 0)
                            {
                                C1flexEvaluation[5, m] = Convert.ToString(Found1.Rows[0]["value"]);
                            }
                        }

                    }
                }
            }
            if (C1flexEvaluation.Cols > 0)
            {
                for (int k = 2; k < C1flexEvaluation.Cols; k++)
                {
                    if (Convert.ToString(C1flexEvaluation[4, k]) != "" && Convert.ToString(C1flexEvaluation[5, k]) != "")
                    {
                        C1flexEvaluation[6, k] = Convert.ToDouble(C1flexEvaluation[4, k]) + Convert.ToDouble(C1flexEvaluation[5, k]);
                    }
                    if (Convert.ToString(C1flexEvaluation[6, k]) != "")
                    {
                        if (Convert.ToDouble(C1flexEvaluation[6, k]) > 80)
                        {
                            int t=getIndexofNumber(Convert.ToString(C1flexEvaluation[1, k]));
                            C1flexEvaluation[8, k] = "L" + (t + 1);
                        }
                        else if (60 < Convert.ToDouble(C1flexEvaluation[6, k]) && Convert.ToDouble(C1flexEvaluation[6, k])<80)
                        {
                            int t=getIndexofNumber(Convert.ToString(C1flexEvaluation[1, k]));
                            C1flexEvaluation[8, k] = Convert.ToString(C1flexEvaluation[1, k]);
                        }
                        else if (50 < Convert.ToDouble(C1flexEvaluation[6, k]) && Convert.ToDouble(C1flexEvaluation[6, k]) < 60)
                        {
                            int t = getIndexofNumber(Convert.ToString(C1flexEvaluation[1, k]));
                            C1flexEvaluation[8, k] = "L" + (t - 1);
                        }
                        else if (Convert.ToDouble(C1flexEvaluation[6, k]) < 50)
                        {
                            int t = getIndexofNumber(Convert.ToString(C1flexEvaluation[1, k]));
                            C1flexEvaluation[8, k] = "";
                        }
                    }
                }
            }
            

            if (C1flexEvaluation.Cols > 0)
            {
                C1flexEvaluation.AllowEditing = true;
                for (int i = 0; i < C1flexEvaluation.Cols; i++)
                {
                    if (i == 0 || i == 1)
                    {
                        C1flexEvaluation.ColumnCollection[i].AllowEditing = false;
                        C1flexEvaluation.AutoSizeCols();
                    }
                    else
                    {
                        C1flexEvaluation.ColumnCollection[i].AllowEditing = true;
                        C1flexEvaluation.set_ColWidth(i, 100);
                        //this.C1flexEvaluation.Rows[C1flexEvaluation.Rows - 2].Height = 3 * this.C1flexEvaluation.Rows.DefaultSize;
                        C1flexEvaluation.AllowMerging = AllowMergingEnum.Free;
                        C1flexEvaluation.set_RowHeight(C1flexEvaluation.Rows - 2, 50);
                        this.C1flexEvaluation.Styles["Fixed"].WordWrap = true;
                        C1flexEvaluation.set_MergeRow(C1flexEvaluation.Rows - 1, true);
                        C1flexEvaluation.set_MergeRow(C1flexEvaluation.Rows - 3, true);
                        C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, TextAlignEnum.CenterCenter);
                    }
                }
            }
            C1flexEvaluation.AllowEditing = false;
        }
        private int getIndexofNumber(string cell)
        {
            int indexofNum = -1;
            foreach (char c in cell)
            {
                indexofNum++;
                if (Char.IsDigit(c))
                {
                    return indexofNum;
                }
            }
            return indexofNum;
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
            DtData.Columns.Add(new DataColumn("Status", typeof(string)));
            DtData.Columns.Add(new DataColumn("Operations", typeof(string)));
            DtData.Columns.Add(new DataColumn("value", typeof(string)));
            DtData.Columns.Add(new DataColumn("Slno", typeof(int)));

            for (int i = 1; i < C1flexEvaluation.Rows; i++)
            {
                if (i != C1flexEvaluation.Rows - 2)
                {
                    for (int j = 2; j < C1flexEvaluation.Cols; j++)
                    {
                        DRow = DtData.NewRow();
                        DRow["EntryNo"] = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                        DRow["Status"] = Convert.ToString(C1flexEvaluation[i, 1]);
                        DRow["Operations"] = Convert.ToString(C1flexEvaluation[0, j]);
                        DRow["value"] = Convert.ToString(C1flexEvaluation[i, j]);
                        DRow["Slno"] = Convert.ToInt64(1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
            }

            DtInsert = BL.InsertSkillAssessment(TxtEntryNo.Text + "/" + TxtAccyear.Text, DTPEnt.Text,
                TxtAccyear.Text, _intIncNo.ToString(),TxtEmpCode.Text, DtAllocate, MdlAuto.StrUserName, FlagType,MdlAuto.SystemIP,TxtAppCode.Text,TxtRemarks.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                C1flexEvaluation.DataSource = null;
                C1flexEvaluation.Rows = 1;
                C1flexEvaluation.Rows = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Operator Skill Assessment");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
                {
                    DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                Data();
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
            Filldt = BL.selectSkillAssessment("Fill", "", "", DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["EmployeeName"]);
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
                    _intIncNo = SW.SWGetMaxCode1("Tbl_SkillAssessmentHD", "IncNo", "1", "1", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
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
                    case "Faculty":
                        SW.SWComSearch("TrainingCallSearch", "Faculty", "Faculty", "", "", "", "", "", "", "", "", "");
                        break;
                    case "ApprovedBy":
                        SW.SWComSearch("TrainingCallSearch", "Faculty", "ApprovedBy", "", "", "", "", "", "", "", "", "");
                        break;
                    case "SkillAssessment":
                        SW.SWComSearch("TrainingCallSearch", "SkillAssessment", "SkillAssessment", DTP1.Text, DTP2.Text, "", "", "", "", "", "", "");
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
                    case "Faculty":
                        TxtEmpCode.Text = FrmViewNew.listvar;
                        TxtEmployeeName.Text = FrmViewNew.ListSubVar;
                        Process();
                        break;
                    case "SkillAssessment":
                        TxtSEntryNo.Text = FrmViewNew.listvar;
                        break;
                    case "ApprovedBy":
                        TxtAppCode.Text = FrmViewNew.listvar;
                        TxtApprovedBy.Text = FrmViewNew.ListSubVar;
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
                    SW.SetFunctionalrights("Training", "Operator Skill Assessment");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    C1flexEvaluation.DataSource = null;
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
                    Data();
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
            Filldt = BL.selectSkillAssessment("Get", TxtSEntryNo.Text, "", DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["EmployeeName"]);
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
                DS = BL.selectSkillAssessment("SelectHd", ProgramName, "", DTP1.Text, DTP2.Text);
                if (DS.Rows.Count > 0)
                {
                    DTPEnt.Text = Convert.ToDateTime(DS.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                    TxtAccyear.Text = Convert.ToString(DS.Rows[0]["AccountYear"]);
                    TxtEmpCode.Text = Convert.ToString(DS.Rows[0]["OperatorName"]);
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(DS.Rows[0]["OperatorName"]));
                    TxtApprovedBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(DS.Rows[0]["ApprovedBy"]));
                    TxtRemarks.Text = Convert.ToString(DS.Rows[0]["Remarks"]);
                    TxtAppCode.Text = Convert.ToString(DS.Rows[0]["ApprovedBy"]);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String FlagType, String ProgramName)
        {
            C1flexEvaluation.DataSource = null;
            DataTable dtDataselect = new DataTable();
            dtDataselect = BL.selectSkillAssessment("SelectDt", ProgramName, "", "", "");
            
                C1flexEvaluation.Rows = 1;
                C1flexEvaluation.Rows = 9;
                C1flexEvaluation.Cols = 2;
                C1flexEvaluation[0, 0] = "SL.No";
                C1flexEvaluation[0, 1] = "Status";



                C1flexEvaluation[1, 0] = "1";
                C1flexEvaluation[1, 1] = "Self Evaluation Level";
                C1flexEvaluation[2, 0] = "2";
                C1flexEvaluation[2, 1] = "Theory Examination Marks(actual)";
                C1flexEvaluation[3, 0] = "3";
                C1flexEvaluation[3, 1] = "Cell Leader Evaluation Marks(actual)";
                C1flexEvaluation[4, 0] = "4";
                C1flexEvaluation[4, 1] = "Theory Examination Marks(40%)";
                C1flexEvaluation[5, 0] = "5";
                C1flexEvaluation[5, 1] = "Cell Leader Evaluation Marks(60%)";
                C1flexEvaluation[6, 0] = "Total Marks(100%)";
                C1flexEvaluation[6, 1] = "Total Marks(100%)";
                C1flexEvaluation[7, 0] = "";
                C1flexEvaluation[7, 1] = "";

                C1flexEvaluation[8, 0] = "Skill Level After Evaluation";
                C1flexEvaluation[8, 1] = "Skill Level After Evaluation";

                C1flexEvaluation.AllowMerging = AllowMergingEnum.Free;
                DataTable dtData = new DataTable();
                dtData = BL.selectSkillAssessment("Process", "", "", "", "");
                if (dtData.Rows.Count > 0)
                {
                    for (int i = 0; i < dtData.Rows.Count; i++)
                    {
                        C1flexEvaluation.Cols += 1;
                        C1flexEvaluation[0, C1flexEvaluation.Cols - 1] = Convert.ToString(dtData.Rows[i]["Operation"]);
                    }
                }
                DataSet Data = new DataSet();
                Data = BL.selectSkillAssessment1("GridData", "", TxtEmpCode.Text, "", "");
                if (Data.Tables[0].Rows.Count > 0)
                {
                    if (C1flexEvaluation.Cols > 0)
                    {
                        if (C1flexEvaluation.Rows > 0)
                        {
                            for (int m = 2; m < C1flexEvaluation.Cols; m++)
                            {
                                var Results = from Row in Data.Tables[0].AsEnumerable()
                                              where Row.Field<string>("Operation") == Convert.ToString(C1flexEvaluation[0, m])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    C1flexEvaluation[1, m] = Convert.ToString(Found1.Rows[0]["Level"]);
                                }
                            }

                        }
                    }
                }
                if (Data.Tables[1].Rows.Count > 0)
                {
                    if (C1flexEvaluation.Cols > 0)
                    {
                        if (C1flexEvaluation.Rows > 0)
                        {
                            for (int m = 2; m < C1flexEvaluation.Cols; m++)
                            {
                                var Results = from Row in Data.Tables[1].AsEnumerable()
                                              where Row.Field<string>("Program") == Convert.ToString(C1flexEvaluation[0, m])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    C1flexEvaluation[2, m] = Convert.ToString(Found1.Rows[0]["Mark"]);
                                }
                            }

                        }
                    }
                }
                if (Data.Tables[2].Rows.Count > 0)
                {
                    if (C1flexEvaluation.Cols > 0)
                    {
                        if (C1flexEvaluation.Rows > 0)
                        {
                            for (int m = 2; m < C1flexEvaluation.Cols; m++)
                            {
                                var Results = from Row in Data.Tables[2].AsEnumerable()
                                              where Row.Field<string>("Operations") == Convert.ToString(C1flexEvaluation[0, m])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    C1flexEvaluation[3, m] = Convert.ToString(Found1.Rows[0]["value"]);
                                }
                            }

                        }
                    }
                }
                if (Data.Tables[3].Rows.Count > 0)
                {
                    if (C1flexEvaluation.Cols > 0)
                    {
                        if (C1flexEvaluation.Rows > 0)
                        {
                            for (int m = 2; m < C1flexEvaluation.Cols; m++)
                            {
                                var Results = from Row in Data.Tables[3].AsEnumerable()
                                              where Row.Field<string>("Program") == Convert.ToString(C1flexEvaluation[0, m])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    C1flexEvaluation[4, m] = Convert.ToString(Found1.Rows[0]["Mark"]);
                                }
                            }

                        }
                    }
                }
                if (Data.Tables[4].Rows.Count > 0)
                {
                    if (C1flexEvaluation.Cols > 0)
                    {
                        if (C1flexEvaluation.Rows > 0)
                        {
                            for (int m = 2; m < C1flexEvaluation.Cols; m++)
                            {
                                var Results = from Row in Data.Tables[4].AsEnumerable()
                                              where Row.Field<string>("Operations") == Convert.ToString(C1flexEvaluation[0, m])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    C1flexEvaluation[5, m] = Convert.ToString(Found1.Rows[0]["value"]);
                                }
                            }

                        }
                    }
                }
                if (dtDataselect.Rows.Count > 0)
                {
                    if (C1flexEvaluation.Cols > 0)
                    {
                        if (C1flexEvaluation.Rows > 0)
                        {
                            for (int A = 1; A < C1flexEvaluation.Rows - 2; A++)
                            {
                                for (int m = 2; m < C1flexEvaluation.Cols; m++)
                                {
                                    var Results = from Row in dtDataselect.AsEnumerable()
                                                  where Row.Field<string>("Operations") == Convert.ToString(C1flexEvaluation[0, m])
                                                  && Row.Field<string>("Status") == Convert.ToString(C1flexEvaluation[A, 1])
                                                  select Row;
                                    DataTable Found1 = new DataTable();
                                    if (Results.Any())
                                    {
                                        Found1 = Results.CopyToDataTable();
                                    }
                                    if (Found1.Rows.Count > 0)
                                    {
                                        C1flexEvaluation[A, m] = Convert.ToString(Found1.Rows[0]["Value"]);
                                    }
                                }
                            }
                        }


                    }
                }
                if (C1flexEvaluation.Cols > 0)
                {
                    for (int k = 2; k < C1flexEvaluation.Cols; k++)
                    {
                        if (Convert.ToString(C1flexEvaluation[4, k]) != "" && Convert.ToString(C1flexEvaluation[5, k]) != "")
                        {
                            C1flexEvaluation[6, k] = Convert.ToDouble(C1flexEvaluation[4, k]) + Convert.ToDouble(C1flexEvaluation[5, k]);
                        }
                        if (Convert.ToString(C1flexEvaluation[6, k]) != "")
                        {
                            if (Convert.ToDouble(C1flexEvaluation[6, k]) > 80)
                            {
                                int t = getIndexofNumber(Convert.ToString(C1flexEvaluation[1, k]));
                                C1flexEvaluation[8, k] = "L" + (t + 1);
                            }
                            else if (60 < Convert.ToDouble(C1flexEvaluation[6, k]) && Convert.ToDouble(C1flexEvaluation[6, k]) < 80)
                            {
                                int t = getIndexofNumber(Convert.ToString(C1flexEvaluation[1, k]));
                                C1flexEvaluation[8, k] = Convert.ToString(C1flexEvaluation[1, k]);
                            }
                            else if (50 < Convert.ToDouble(C1flexEvaluation[6, k]) && Convert.ToDouble(C1flexEvaluation[6, k]) < 60)
                            {
                                int t = getIndexofNumber(Convert.ToString(C1flexEvaluation[1, k]));
                                C1flexEvaluation[8, k] = "L" + (t - 1);
                            }
                            else if (Convert.ToDouble(C1flexEvaluation[6, k]) < 50)
                            {
                                int t = getIndexofNumber(Convert.ToString(C1flexEvaluation[1, k]));
                                C1flexEvaluation[8, k] = "";
                            }
                        }
                    }
                }


                if (C1flexEvaluation.Cols > 0)
                {
                    C1flexEvaluation.AllowEditing = true;
                    for (int i = 0; i < C1flexEvaluation.Cols; i++)
                    {
                        if (i == 0 || i == 1)
                        {
                            C1flexEvaluation.ColumnCollection[i].AllowEditing = false;
                            C1flexEvaluation.AutoSizeCols();
                        }
                        else
                        {
                            C1flexEvaluation.ColumnCollection[i].AllowEditing = true;
                            C1flexEvaluation.set_ColWidth(i, 100);
                            //this.C1flexEvaluation.Rows[C1flexEvaluation.Rows - 2].Height = 3 * this.C1flexEvaluation.Rows.DefaultSize;
                            C1flexEvaluation.AllowMerging = AllowMergingEnum.Free;
                            C1flexEvaluation.set_RowHeight(C1flexEvaluation.Rows - 2, 50);
                            this.C1flexEvaluation.Styles["Fixed"].WordWrap = true;
                            C1flexEvaluation.set_MergeRow(C1flexEvaluation.Rows - 1, true);
                            C1flexEvaluation.set_MergeRow(C1flexEvaluation.Rows - 3, true);
                            C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, C1flexEvaluation.Rows - 3, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, TextAlignEnum.CenterCenter);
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
                                Data();
                                tabControl1.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Training", "Operator Skill Assessment");
                            }
                            else if (FlxParticipants.ColSel == 5)
                            {
                                StrAction = "Delete";
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteSkillAssessment("Delete", Convert.ToString(FlxParticipants[selectedRow, 1]), "", DTP1.Text, DTP2.Text);
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FlxParticipants.Rows.Count = 1;
                                    FlxParticipants.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    SW.SetFunctionalrights("Training", "Operator Skill Assessment");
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

        private void TxtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Faculty");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillAssessment");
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
                    Callsearch("Faculty");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillAssessment");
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
                    Callsearch("Faculty");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillAssessment");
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
                Callsearch("SkillAssessment");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillAssessment");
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
                    Callsearch("SkillAssessment");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillAssessment");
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
                    Callsearch("SkillAssessment");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillAssessment");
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

        private void TxtAppCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillAssessment");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillAssessment");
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

        private void TxtAppCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillAssessment");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppCode_Enter(object sender, EventArgs e)
        {
            LblApprovedHelp.Visible = true;
        }

        private void TxtAppCode_Leave(object sender, EventArgs e)
        {
            LblApprovedHelp.Visible = false;
        }

    }
}
