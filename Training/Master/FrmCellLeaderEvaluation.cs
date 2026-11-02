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
    public partial class FrmCellLeaderEvaluation : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;

        public FrmCellLeaderEvaluation()
        {
            InitializeComponent();
        }

        private void FrmCellLeaderEvaluation_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "CellLeader Evaluation");
            CodeGen();
            DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            //Process();
        }
        private void Process()
        {
            C1flexEvaluation.Rows = 1;
            C1flexEvaluation.Cols = 3;
            C1flexEvaluation[0, 0] = "SL.No";
            C1flexEvaluation[0, 2] = "Description";
            C1flexEvaluation.AllowMerging = AllowMergingEnum.Free;
            DataTable dtData = new DataTable();
            dtData = BL.selectCellLeaderEvaluation("SelectDtdata", "", "", "", "");
            DataTable DTop = new DataTable();
            DTop = BL.selectSkillAssessment("Process", "", "", "", "");
            if (dtData.Rows.Count > 0)
            {
                for (int i = 0; i < dtData.Rows.Count; i++)
                {
                    C1flexEvaluation.Rows += 1;
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 0] =Convert.ToString(dtData.Rows[i]["SL.No"]);
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = Convert.ToString(dtData.Rows[i]["ID"]);
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 2] = Convert.ToString(dtData.Rows[i]["Dimension"]);
                }
            }
            int Rowcount = C1flexEvaluation.Rows;
            C1flexEvaluation.Rows+= 4;
            if (DTop.Rows.Count > 0)
            {
                for (int i = 0; i < DTop.Rows.Count; i++)
                {
                    C1flexEvaluation.Cols += 1;
                    C1flexEvaluation[0, C1flexEvaluation.Cols - 1] = Convert.ToString(DTop.Rows[i]["Operation"]);
                    C1flexEvaluation[C1flexEvaluation.Rows - 4, C1flexEvaluation.Cols - 1] = (Rowcount -1) * 3;
                }
            }
           
            C1flexEvaluation[C1flexEvaluation.Rows - 3, 2] = "Total Marks";
            C1flexEvaluation[C1flexEvaluation.Rows - 2, 2] = "Status";
            if (C1flexEvaluation.Cols > 0)
            {
                int ColCount = C1flexEvaluation.Cols;
                Double SplitCols = Math.Round(Convert.ToDouble((ColCount - 2) / 3));
                int j = Convert.ToInt32(SplitCols);
                for (int i = 3; i <= j; i++)
                {
                    C1flexEvaluation[C1flexEvaluation.Rows - 2, i] = "He is not able to perform the process in time,and unaware of quality requirements";
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, i] = "1";
                }
                for (int i = j; i <= j + j; i++)
                {
                    C1flexEvaluation[C1flexEvaluation.Rows - 2, i] = "He can perform the process but not meeting quality requirements";
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, i] = "2";
                }
                for (int i = j + j; i < C1flexEvaluation.Cols; i++)
                {
                    C1flexEvaluation[C1flexEvaluation.Rows - 2, i] = "he is Performing the Process well,but some times misses the quality requirements";
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, i] = "3";
                }
            }

            if (C1flexEvaluation.Cols > 0)
            {
                C1flexEvaluation.set_ColHidden(1, true);
                C1flexEvaluation.AllowEditing=true;
                for (int i = 0; i < C1flexEvaluation.Cols; i++)
                {
                    if (i == 0 || i == 1 || i == 2)
                    {
                        C1flexEvaluation.ColumnCollection[i].AllowEditing = false;
                        C1flexEvaluation.AutoSizeCols();
                    }
                    else
                    {
                        C1flexEvaluation.ColumnCollection[i].AllowEditing = true;
                        C1flexEvaluation.set_ColWidth(i, 100);
                        C1flexEvaluation.ColumnCollection[i].Editor = textBox1;
                        //this.C1flexEvaluation.Rows[C1flexEvaluation.Rows - 2].Height = 3 * this.C1flexEvaluation.Rows.DefaultSize;
                        C1flexEvaluation.AllowMerging = AllowMergingEnum.Free;
                        C1flexEvaluation.set_RowHeight(C1flexEvaluation.Rows - 2, 50);
                        this.C1flexEvaluation.Styles["Fixed"].WordWrap = true;
                        C1flexEvaluation.set_MergeRow(C1flexEvaluation.Rows - 1, true);
                        C1flexEvaluation.set_MergeRow(C1flexEvaluation.Rows - 2, true);
                        C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, C1flexEvaluation.Rows - 2, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, TextAlignEnum.CenterCenter);
                    }
                }
            }
            C1flexEvaluation.AutoSizeRows();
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
            DtData.Columns.Add(new DataColumn("Dimension_ID", typeof(int)));
            DtData.Columns.Add(new DataColumn("Operations", typeof(String)));
            DtData.Columns.Add(new DataColumn("Value", typeof(int)));

            DtData.Columns.Add(new DataColumn("Slno", typeof(int)));

            for (int i = 1; i < C1flexEvaluation.Rows - 4; i++)
            {
                for (int j = 3; j < C1flexEvaluation.Cols; j++)
                {
                    DRow = DtData.NewRow();
                    DRow["EntryNo"] = TxtEntryNo.Text + "/" + TxtAccyear.Text;
                    DRow["Dimension_ID"] = Convert.ToInt32(C1flexEvaluation[i, 1]);
                    DRow["Operations"] = Convert.ToString(C1flexEvaluation[0, j]);
                    DRow["Value"] = !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, j])) ? Convert.ToUInt32(C1flexEvaluation[i, j]) : 0;
                    DRow["Slno"] = Convert.ToInt64(i);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            DtInsert = BL.InsertCellLeaderEvaluation(TxtEntryNo.Text + "/" + TxtAccyear.Text, DTPEnt.Text, TxtAccyear.Text, _intIncNo.ToString(),TxtEmpCode.Text, MdlAuto.SystemIP,
             DtAllocate, MdlAuto.StrUserName, FlagType);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                C1flexEvaluation.DataSource = null;
                C1flexEvaluation.Rows = 1;
                C1flexEvaluation.Rows = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "CellLeader Evaluation");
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
            FlxParticipants.Rows.Count = 1;
            Filldt = BL.selectCellLeaderEvaluation("Fill", "", "", DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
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
                    _intIncNo = SW.SWGetMaxCode1("Tbl_LeaderEvaluationHD", "IncNo", "1", "1", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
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

                    case "LeaderEvaluation":
                        SW.SWComSearch("TrainingCallSearch", "LeaderEvaluation", "LeaderEvaluation", DTP1.Text, DTP2.Text, "", "", "", "", "", "", "");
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
                    case "LeaderEvaluation":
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
                    SW.SetFunctionalrights("Training", "CellLeader Evaluation");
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
            Filldt = BL.selectCellLeaderEvaluation("Get", TxtSEntryNo.Text, "", DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                   // FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["Program"]);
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
                DS = BL.selectCellLeaderEvaluation("SelectHd", ProgramName, "", DTP1.Text, DTP2.Text);
                if (DS.Rows.Count > 0)
                {
                    DTPEnt.Text = Convert.ToDateTime(DS.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                    TxtAccyear.Text = Convert.ToString(DS.Rows[0]["AccountYear"]);
                    TxtEmpCode.Text = Convert.ToString(DS.Rows[0]["OperatorName"]);
                    TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(DS.Rows[0]["OperatorName"]));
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
            C1flexEvaluation[0, 0] = "SL.No";
            C1flexEvaluation[0, 2] = "Description";
            C1flexEvaluation.AllowMerging = AllowMergingEnum.Free;
            DataTable dtData = new DataTable();
            dtData = BL.selectCellLeaderEvaluation("SelectDtdata", "", "", "", "");
            DataTable DTop = new DataTable();
            DTop = BL.selectSkillAssessment("Process", "", "", "", "");
            DataTable DtRecord = new DataTable();
            DtRecord = BL.selectCellLeaderEvaluation("SelectDt", "", ProgramName, "", "");
            if (dtData.Rows.Count > 0)
            {
                for (int i = 0; i < dtData.Rows.Count; i++)
                {
                    C1flexEvaluation.Rows += 1;
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 0] = Convert.ToString(dtData.Rows[i]["SL.No"]);
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 1] = Convert.ToString(dtData.Rows[i]["ID"]);
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, 2] = Convert.ToString(dtData.Rows[i]["Dimension"]);
                }
            }
            int Rowcount = C1flexEvaluation.Rows;
            C1flexEvaluation.Rows += 4;
            if (DTop.Rows.Count > 0)
            {
                for (int i = 0; i < DTop.Rows.Count; i++)
                {
                    C1flexEvaluation.Cols += 1;
                    C1flexEvaluation[0, C1flexEvaluation.Cols - 1] = Convert.ToString(DTop.Rows[i]["Operation"]);
                    C1flexEvaluation[C1flexEvaluation.Rows - 4, C1flexEvaluation.Cols - 1] = (Rowcount - 1) * 3;
                }
            }

            C1flexEvaluation[C1flexEvaluation.Rows - 3, 2] = "Total Marks";
            C1flexEvaluation[C1flexEvaluation.Rows - 2, 2] = "Status";
            if (C1flexEvaluation.Cols > 0)
            {
                int ColCount = C1flexEvaluation.Cols;
                Double SplitCols = Math.Round(Convert.ToDouble((ColCount - 2) / 3));
                int j = Convert.ToInt32(SplitCols);
                for (int i = 3; i <= j; i++)
                {
                    C1flexEvaluation[C1flexEvaluation.Rows - 2, i] = "He is not able to perform the process in time,and unaware of quality requirements";
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, i] = "1";
                }
                for (int i = j; i <= j + j; i++)
                {
                    C1flexEvaluation[C1flexEvaluation.Rows - 2, i] = "He can perform the process but not meeting quality requirements";
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, i] = "2";
                }
                for (int i = j + j; i < C1flexEvaluation.Cols; i++)
                {
                    C1flexEvaluation[C1flexEvaluation.Rows - 2, i] = "he is Performing the Process well,but some times misses the quality requirements";
                    C1flexEvaluation[C1flexEvaluation.Rows - 1, i] = "3";
                }
            }
            if (DtRecord.Rows.Count > 0)
            {
                if (C1flexEvaluation.Cols > 0)
                {
                    if (C1flexEvaluation.Rows > 0)
                    {
                        for (int A = 1; A < C1flexEvaluation.Rows - 4; A++)
                        {
                            for (int m = 3; m < C1flexEvaluation.Cols; m++)
                            {
                                var Results = from Row in DtRecord.AsEnumerable()
                                              where Row.Field<string>("Operations") == Convert.ToString(C1flexEvaluation[0, m])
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
                C1flexEvaluation.set_ColHidden(1, true);
                C1flexEvaluation.AllowEditing = true;
                for (int i = 0; i < C1flexEvaluation.Cols; i++)
                {
                    if (i == 0 || i == 1 || i == 2)
                    {
                        C1flexEvaluation.ColumnCollection[i].AllowEditing = false;
                        C1flexEvaluation.AutoSizeCols();
                    }
                    else
                    {
                        C1flexEvaluation.ColumnCollection[i].AllowEditing = true;
                        C1flexEvaluation.set_ColWidth(i, 100);
                        C1flexEvaluation.ColumnCollection[i].Editor = textBox1;
                        //this.C1flexEvaluation.Rows[C1flexEvaluation.Rows - 2].Height = 3 * this.C1flexEvaluation.Rows.DefaultSize;
                        C1flexEvaluation.AllowMerging = AllowMergingEnum.Free;
                        C1flexEvaluation.set_RowHeight(C1flexEvaluation.Rows - 2, 50);
                        this.C1flexEvaluation.Styles["Fixed"].WordWrap = true;
                        C1flexEvaluation.set_MergeRow(C1flexEvaluation.Rows - 1, true);
                        C1flexEvaluation.set_MergeRow(C1flexEvaluation.Rows - 2, true);
                        C1flexEvaluation.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, C1flexEvaluation.Rows - 2, 0, C1flexEvaluation.Rows - 1, C1flexEvaluation.Cols - 1, TextAlignEnum.CenterCenter);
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
                                TbCntrl.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Training", "CellLeader Evaluation");
                            }
                            else if (FlxParticipants.ColSel == 5)
                            {
                                StrAction = "Delete";
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteCellLeaderEvaluation("Delete", Convert.ToString(FlxParticipants[selectedRow, 1]), "", DTP1.Text, DTP2.Text);
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FlxParticipants.Rows.Count = 1;
                                    FlxParticipants.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    SW.SetFunctionalrights("Training", "CellLeader Evaluation");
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

        private void C1flexEvaluation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (C1flexEvaluation.ColSel != 0 || C1flexEvaluation.ColSel != 1)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number <= 3)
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

        private void C1flexEvaluation_KeyPressEdit(object sender, KeyPressEditEventArgs e)
        {
            if (C1flexEvaluation.ColSel != 0 || C1flexEvaluation.ColSel != 1)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number <= 3)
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

        private void TxtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Faculty");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "LeaderEvaluation");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "LeaderEvaluation");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "LeaderEvaluation");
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

        private void C1flexEvaluation_Validating(object sender, CancelEventArgs e)
        {
                 
        }

        private void C1flexEvaluation_Validated(object sender, EventArgs e)
        {
            double F = 0, T = 0, D = 0, P = 0, O = 0, H = 0, L = 0;
            if (C1flexEvaluation.Rows > 0)
            {
                for (int i = 1; i < C1flexEvaluation.Rows - 4; i++)
                {
                    F += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 3])) ? Convert.ToUInt32(C1flexEvaluation[i, 3]) : 0;
                    T += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 4])) ? Convert.ToUInt32(C1flexEvaluation[i, 4]) : 0;
                    D += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 5])) ? Convert.ToUInt32(C1flexEvaluation[i, 5]) : 0;
                    P += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 6])) ? Convert.ToUInt32(C1flexEvaluation[i, 6]) : 0;
                    O += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 7])) ? Convert.ToUInt32(C1flexEvaluation[i, 7]) : 0;
                    H += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 8])) ? Convert.ToUInt32(C1flexEvaluation[i, 8]) : 0;
                    L += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 9])) ? Convert.ToUInt32(C1flexEvaluation[i, 9]) : 0;
                }
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 3] = F;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 4] = T;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 5] = D;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 6] = P;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 7] = O;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 8] = H;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 9] = L;

            }
        }

        private void C1flexEvaluation_EnterCell(object sender, EventArgs e)
        {
         
        }

        private void C1flexEvaluation_Enter(object sender, EventArgs e)
        {
            //double F = 0, T = 0, D = 0, P = 0, O = 0, H = 0, L = 0;
            //if (C1flexEvaluation.Rows > 0)
            //{
            //    for (int i = 1; i < C1flexEvaluation.Rows - 4; i++)
            //    {
            //        F += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 3])) ? Convert.ToUInt32(C1flexEvaluation[i, 3]) : 0;
            //        T += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 4])) ? Convert.ToUInt32(C1flexEvaluation[i, 4]) : 0;
            //        D += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 5])) ? Convert.ToUInt32(C1flexEvaluation[i, 5]) : 0;
            //        P += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 6])) ? Convert.ToUInt32(C1flexEvaluation[i, 6]) : 0;
            //        O += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 7])) ? Convert.ToUInt32(C1flexEvaluation[i, 7]) : 0;
            //        H += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 8])) ? Convert.ToUInt32(C1flexEvaluation[i, 8]) : 0;
            //        L += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 9])) ? Convert.ToUInt32(C1flexEvaluation[i, 9]) : 0;
            //    }
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 3] = F;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 4] = T;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 5] = D;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 6] = P;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 7] = O;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 8] = H;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 9] = L;

            //}
        }

        private void C1flexEvaluation_LeaveCell(object sender, EventArgs e)
        {
            //double F = 0, T = 0, D = 0, P = 0, O = 0, H = 0, L = 0;
            //if (C1flexEvaluation.Rows > 0)
            //{
            //    for (int i = 1; i < C1flexEvaluation.Rows - 4; i++)
            //    {
            //        F += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 3])) ? Convert.ToUInt32(C1flexEvaluation[i, 3]) : 0;
            //        T += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 4])) ? Convert.ToUInt32(C1flexEvaluation[i, 4]) : 0;
            //        D += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 5])) ? Convert.ToUInt32(C1flexEvaluation[i, 5]) : 0;
            //        P += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 6])) ? Convert.ToUInt32(C1flexEvaluation[i, 6]) : 0;
            //        O += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 7])) ? Convert.ToUInt32(C1flexEvaluation[i, 7]) : 0;
            //        H += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 8])) ? Convert.ToUInt32(C1flexEvaluation[i, 8]) : 0;
            //        L += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 9])) ? Convert.ToUInt32(C1flexEvaluation[i, 9]) : 0;
            //    }
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 3] = F;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 4] = T;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 5] = D;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 6] = P;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 7] = O;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 8] = H;
            //    C1flexEvaluation[C1flexEvaluation.Rows - 4, 9] = L;

            //}

        }

        private void C1flexEvaluation_TextChanged(object sender, EventArgs e)
        {
            double F = 0, T = 0, D = 0, P = 0, O = 0, H = 0, L = 0;
            if (C1flexEvaluation.Rows > 0)
            {
                for (int i = 1; i < C1flexEvaluation.Rows - 4; i++)
                {
                    F += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 3])) ? Convert.ToUInt32(C1flexEvaluation[i, 3]) : 0;
                    T += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 4])) ? Convert.ToUInt32(C1flexEvaluation[i, 4]) : 0;
                    D += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 5])) ? Convert.ToUInt32(C1flexEvaluation[i, 5]) : 0;
                    P += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 6])) ? Convert.ToUInt32(C1flexEvaluation[i, 6]) : 0;
                    O += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 7])) ? Convert.ToUInt32(C1flexEvaluation[i, 7]) : 0;
                    H += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 8])) ? Convert.ToUInt32(C1flexEvaluation[i, 8]) : 0;
                    L += !string.IsNullOrEmpty(Convert.ToString(C1flexEvaluation[i, 9])) ? Convert.ToUInt32(C1flexEvaluation[i, 9]) : 0;
                }
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 3] = F;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 4] = T;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 5] = D;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 6] = P;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 7] = O;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 8] = H;
                C1flexEvaluation[C1flexEvaluation.Rows - 4, 9] = L;

            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LeaderEvaluation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "LeaderEvaluation");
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
                    Callsearch("LeaderEvaluation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "LeaderEvaluation");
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
                    Callsearch("LeaderEvaluation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "LeaderEvaluation");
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

        private void TbAdd_Click(object sender, EventArgs e)
        {

        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void C1flexEvaluation_Click(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void label8_Click(object sender, EventArgs e)
        {

        }

        private void TxtEmployeeName_TextChanged(object sender, EventArgs e)
        {

        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void DTPEnt_ValueChanged(object sender, EventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void TxtEntryNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtAccyear_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEmpCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TbEdit_Click(object sender, EventArgs e)
        {

        }

        private void groupBox4_Enter(object sender, EventArgs e)
        {

        }

        private void FlxParticipants_Click(object sender, EventArgs e)
        {

        }

        private void label10_Click(object sender, EventArgs e)
        {

        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {

        }

        private void LblTo_Click(object sender, EventArgs e)
        {

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void LblFr_Click(object sender, EventArgs e)
        {

        }

        private void LblSHlp_Click(object sender, EventArgs e)
        {

        }

    }
}
