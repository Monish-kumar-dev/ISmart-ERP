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
    public partial class FrmSkillMaster : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmSkillMaster()
        {
            InitializeComponent();
        }
        private void FrmSkillMaster_Load(object sender, EventArgs e)
        {
            CodeGen();
            SW.SetFunctionalrights("Training", "Skill Master");
            Department();
            FlxSkills.AllowEditing = true;
            FlxDepartment.AllowEditing = true;
            FlxDepartment.ColumnCollection[2].AllowEditing = true;
            FlxDepartment.ColumnCollection[1].AllowEditing = false;
        }
        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_SkillMaster", "IncNo", "1", "1", "1","1");
                    TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void Department()
        {
            DataTable dt = new DataTable();
            dt = BL.selectSkillMaster("Process", "");
            FlxDepartment.Rows = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxDepartment.Rows += 1;
                    FlxDepartment[FlxDepartment.Rows - 1, 1] = Convert.ToString(dt.Rows[i]["DepartmentName"]);
                    FlxDepartment[FlxDepartment.Rows - 1, 3] = Convert.ToString(dt.Rows[i]["DepartmentCode"]);
                }

            }
            SW.SWRowHeaderNocomp(FlxDepartment);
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
                if (checkvalue() == false)
                {
                    MessageBox.Show("Please select any one department", SW.strCompanyName);
                    return;
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlxSkills))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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
        private bool checkvalue()
        {
            bool value = false;
            for (int i = 1; i < FlxDepartment.Rows; i++)
            {
                if (Convert.ToInt32(FlxDepartment[i, 2]) == 1)
                {
                    value = true;
                }
            }
            return value;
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
            DtData.Columns.Add(new DataColumn("SkillCategory", typeof(string)));
            DtData.Columns.Add(new DataColumn("Skills", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 1; i < FlxSkills.Rows; i++)
            {
                DRow = DtData.NewRow();
                DRow["SkillCategory"] = TxtSkillCategory.Text;
                DRow["Skills"] = Convert.ToString(FlxSkills[i, 1]);
                DRow["SlNo"] = Convert.ToInt64(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();

            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("SkillCategory", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Department", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Select1", typeof(int)));
            DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 1; i < FlxDepartment.Rows; i++)
            {
                if (Convert.ToInt32(FlxDepartment[i, 2]) == 1)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["SkillCategory"] = TxtSkillCategory.Text;
                    DRow1["Department"] = Convert.ToString(FlxDepartment[i, 3]);
                    DRow1["Select1"] = Convert.ToInt32(FlxDepartment[i, 2]);
                    DRow1["SlNo"] = Convert.ToInt64(i);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
            }

            DtInsert = BL.InsertSkillMaster(TxtSkillCategory.Text, SWOT_MFG.MdlAuto.StrUserName, MdlAuto.SystemIP, FlagType, DtAllocate, DtAllocate1,TxtOperationCode.Text,_intIncNo.ToString(),TxtEntryNo.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlxSkills.Rows = 1;
                FlxSkills.Rows = 2;
                FlxDepartment.Rows = 1;
                FlxDepartment.Rows = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Skill Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                Department();
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            FGrdProgram.Rows.Count = 1;
            Filldt = BL.selectSkillMaster("Fill","");
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdProgram.Rows.Add();
                    FGrdProgram[FGrdProgram.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FGrdProgram[FGrdProgram.Rows.Count - 1, 2] = Convert.ToString(Filldt.Rows[i]["SkillCategory"]);
                }
            }
            SW.SWRowHeaderNoComp(FGrdProgram);
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SkillCategory":
                        SW.SWComSearch("TrainingCallSearch", "SkillCategory", "SkillCategory", "", "", "", "", "", "", "", "", "");
                        break;
                    case "OperationGroupSkill":
                        SW.SWComSearch("TrainingCallSearch", "OperationGroupSkill", "OperationGroupSkill", "", "", "", "", "", "", "", "", "");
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
                    case "SkillCategory":
                        TxtSEntryNo.Text = FrmViewNew.listvar;
                        break;
                    case "OperationGroupSkill":
                        TxtOperationCode.Text = FrmViewNew.listvar;
                        TxtoperationName.Text = FrmViewNew.ListSubVar;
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
                    SW.SetFunctionalrights("Training", "Skill Master");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlxSkills.Rows = 1;
                    FlxSkills.Rows = 2;
                    FlxDepartment.Rows = 1;
                    FlxDepartment.Rows = 2;
                    Department();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWRowHeaderNocomp(FlxDepartment);
                    SW.SWRowHeaderNocomp(FlxSkills);
                    CodeGen();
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

        private void TbCntrlSkill_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCntrlSkill.SelectedTab.Text == "Edit")
                {
                    FGrdProgram.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        FGrdProgram.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                    }
                }
                SW.SWRowHeaderNoComp(FGrdProgram);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtSEntryNo.Clear();
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            TxtSEntryNo.Clear();
            FillGrid();
        }
        public void DisplayHeaderTable(String FlagType, String ProgramName)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectSkillMaster("SelectHd", ProgramName);
                if (DS.Rows.Count > 0)
                {
                    TxtSkillCategory.Text = Convert.ToString(DS.Rows[0]["SkillCategory"]);
                    TxtOperationCode.Text = Convert.ToString(DS.Rows[0]["Operation"]);
                    TxtoperationName.Text = SW.SWGet_Name("OperationName", "viwoperation", "OperationGroupCode", Convert.ToString(DS.Rows[0]["Operation"]));
                    TxtEntryNo.Text = Convert.ToString(DS.Rows[0]["EntryNo"]);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtSkillTable(String FlagType, String ProgramName)
        {

            DataTable DT = new DataTable();
            FlxSkills.Rows = 1;
            DT = BL.selectSkillMaster("SelectSkill", ProgramName);
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlxSkills.Rows += 1;
                FlxSkills[FlxSkills.Rows - 1, 1] = Convert.ToString(DT.Rows[i]["Skills"]);
            }
            SW.SWRowHeaderNocomp(FlxSkills);
        }
        public void DisplayDtDeptTable(String FlagType, String ProgramName)
        {

            DataTable DT = new DataTable();
            FlxDepartment.Rows = 1;
            DT = BL.selectSkillMaster("Selectdept", ProgramName);
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlxDepartment.Rows += 1;
                FlxDepartment[FlxDepartment.Rows - 1, 1] = Convert.ToString(DT.Rows[i]["DepartmentName"]);
                FlxDepartment[FlxDepartment.Rows - 1, 2] = Convert.ToBoolean(DT.Rows[i]["Select1"]);
                FlxDepartment[FlxDepartment.Rows - 1, 3] = Convert.ToString(DT.Rows[i]["Department"]);
            }
            SW.SWRowHeaderNocomp(FlxDepartment);
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            FGrdProgram.Rows.Count = 1;
            Filldt = BL.selectSkillMaster("Get", "");
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdProgram.Rows.Add();
                    FGrdProgram[FGrdProgram.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["SkillCategory"]);
                }
            }
            SW.SWRowHeaderNoComp(FGrdProgram);
        }

        private void FGrdProgram_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FGrdProgram.Row;
                if (FGrdProgram.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdProgram[selectedRow, 1]) != "")
                        {
                            if (FGrdProgram.ColSel == 7)
                            {

                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FGrdProgram[selectedRow, 1]));
                                DisplayHeaderTable("SelectHd", Convert.ToString(FGrdProgram[selectedRow, 1]));
                                DisplayDtSkillTable("SelectDt", Convert.ToString(FGrdProgram[selectedRow, 1]));
                                DisplayDtDeptTable("SelectDt", Convert.ToString(FGrdProgram[selectedRow, 1]));
                                TbCntrlSkill.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Training", "Skill Master");
                            }
                            else if (FGrdProgram.ColSel == 8)
                            {
                                StrAction = "Delete";
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteSkillMaster("Delete", Convert.ToString(FGrdProgram[selectedRow, 1]));
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FGrdProgram.Rows.Count = 1;
                                    FGrdProgram.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    SW.SetFunctionalrights("Training", "Skill Master");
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

        private void FlxSkills_KeyDown(object sender, KeyEventArgs e)
        {
            if (FlxSkills.RowSel >= 1)
            {
                if (FlxSkills.MouseRow > 0)
                {
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                    }
                    if (e.KeyCode == Keys.F2)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            int selectedRow = FlxSkills.Row;
                            if (FlxSkills.Rows > 1)
                            {
                                SW.C1RowDeleteNew(FlxSkills);
                                SW.SWRowHeaderNocomp(FlxSkills);
                            }
                        }
                    }
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = FlxSkills.RowSel;
                        int Col = FlxSkills.ColSel;
                        FlxSkills.Clear(ClearFlags.Content, Row, Col);
                    }
                    else if (e.KeyCode == Keys.F3)
                    {
                        SW.C1RowInsert(FlxSkills);
                        SW.SWRowHeaderNocomp(FlxSkills);
                    }
                    else if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWFlexLastColRowGen(FlxSkills, FlxSkills.Cols, 13);
                    }
                }
                SW.SWRowHeaderNocomp(FlxSkills);
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SkillCategory");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMaster");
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
                    Callsearch("SkillCategory");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMaster");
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
                    Callsearch("SkillCategory");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMaster");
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
            LblELocationHelp.Visible = true;
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            LblELocationHelp.Visible = false;
        }

        private void TxtoperationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("OperationGroupSkill");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMaster");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtoperationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("OperationGroupSkill");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMaster");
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

        private void TxtoperationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("OperationGroupSkill");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillMaster");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtoperationName_Enter(object sender, EventArgs e)
        {
            LblOpHlp.Visible = true;
        }

        private void TxtoperationName_Leave(object sender, EventArgs e)
        {
            LblOpHlp.Visible = false;
        }
    }
}
