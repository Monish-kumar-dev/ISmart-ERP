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
    public partial class FrmSkillUpdate : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmSkillUpdate()
        {
            InitializeComponent();
        }

        private void FrmSkillUpdate_Load(object sender, EventArgs e)
        {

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
            DtData.Columns.Add(new DataColumn("Department", typeof(string)));
            DtData.Columns.Add(new DataColumn("Employee", typeof(string)));
            DtData.Columns.Add(new DataColumn("Category", typeof(string)));
            DtData.Columns.Add(new DataColumn("Skill", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rating", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 2; i < GrdSummary.Rows; i++)
            {
                for (int j = 2; j < GrdSummary.Cols; j++)
                {
                    if (Convert.ToString(GrdSummary[i, j]) != "")
                    {
                        DRow = DtData.NewRow();
                        DRow["Department"] = TxtDepartment.Text;
                        DRow["Employee"] = Convert.ToString(GrdSummary[i, 0]);
                        DRow["Category"] = Convert.ToString(GrdSummary[0, j]);
                        DRow["Skill"] = Convert.ToString(GrdSummary[1, j]);
                        DRow["Rating"] = Convert.ToString(GrdSummary[i, j]);
                        DRow["SlNo"] = Convert.ToInt64(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
            }
            DtInsert = BL.InsertSkillUpdate(TxtdeptCode.Text, SWOT_MFG.MdlAuto.StrUserName, MdlAuto.SystemIP, FlagType, DtAllocate,MdlAuto.StrAccYearNew,TxtSkillCategory.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdSummary.Rows = 1;
                GrdSummary.Rows = 2;
                SW.SWCntrlsClear(this);
               SW.SetFunctionalrights("Training", "Skill Update");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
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
            Filldt = BL.selectSkillUpdate("Fill", "","");
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdProgram.Rows.Add();
                    FGrdProgram[FGrdProgram.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["Department"]);
                    FGrdProgram[FGrdProgram.Rows.Count - 1, 2] = Convert.ToString(Filldt.Rows[i]["DepartmentName"]);
                    FGrdProgram[FGrdProgram.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["SkillCategory"]);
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
                    case "SkillDepartment":
                        SW.SWComSearch("TrainingCallSearch", "SkillDepartment", "SkillDepartment", "", "", "", "", "", "", "", "", "");
                        break;
                    case "SkillDepartments":
                        SW.SWComSearch("TrainingCallSearch", "SkillDepartments", "SkillDepartments", "", "", "", "", "", "", "", "", "");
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
                    case "SkillDepartments":
                        TxtSEntryNo.Text = FrmViewNew.listvar;
                        TxtsskillCategory.Text = FrmViewNew.ListSubVar1;
                        break;
                    case "SkillDepartment":
                        TxtdeptCode.Text = FrmViewNew.listvar;
                        TxtDepartment.Text = FrmViewNew.ListSubVar;
                          DataTable dtdate = new DataTable();
                          dtdate = BL.selectSkillUpdate("SelectMaxDate", TxtdeptCode.Text,"");
                          if (dtdate.Rows.Count > 0)
                          {
                              TxtLastUpdatedDate.Text = Convert.ToString(dtdate.Rows[0]["RevisionDate"]);
                          }
                          TxtSkillCategory.Text = FrmViewNew.ListSubVar1;
                        DisplayDtSkill("", FrmViewNew.listvar,FrmViewNew.ListSubVar1);
                        //DataTable dt = new DataTable();
                        //dt = BL.selectSkillUpdate("Process", TxtdeptCode.Text);
                        //GrdSummary.Rows = 1;
                        //GrdSummary.Rows = 2;
                        //GrdSummary.FixedRows = 2;
                        //GrdSummary.Cols = 1;
                        //GrdSummary.Cols = 2;
                        //GrdSummary.FixedCols = 2;
                        //GrdSummary[0, 0] = "Employee Code";
                        //GrdSummary[1, 0] = "Employee Code";
                        //GrdSummary[0, 1] = "Employee Name";
                        //GrdSummary[1, 1] = "Employee Name";
                        //if (dt.Rows.Count > 0)
                        //{
                        //    for (int i = 0; i < dt.Rows.Count; i++)
                        //    {
                        //        GrdSummary.Rows += 1;
                        //        GrdSummary[GrdSummary.Rows - 1, 0] = Convert.ToString(dt.Rows[i]["EmployeeCode"]);
                        //        GrdSummary[GrdSummary.Rows - 1, 1] = Convert.ToString(dt.Rows[i]["EmployeeName"]);
                        //    }
                        //}
                        // DataTable dtSkills = new DataTable();
                        // dtSkills = BL.selectSkillUpdate("Skills", TxtdeptCode.Text);
                        // if (dtSkills.Rows.Count > 0)
                        // {
                        //     for (int i = 0; i < dtSkills.Rows.Count; i++)
                        //     {
                        //         GrdSummary.Cols += 1;
                        //         GrdSummary[0, GrdSummary.Cols - 1] = Convert.ToString(dtSkills.Rows[i]["SkillCategory"]);
                        //         GrdSummary[1, GrdSummary.Cols - 1] = Convert.ToString(dtSkills.Rows[i]["Skills"]);
                        //         GrdSummary.ColumnCollection[GrdSummary.Cols - 1].AllowEditing = true;
                        //         GrdSummary.ColumnCollection[GrdSummary.Cols - 1].Editor = textBox1;
                        //     }
                        //     GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;
                        //     GrdSummary.AllowEditing = true;
                        //     GrdSummary.ColumnCollection[0].AllowEditing = false;
                        //     GrdSummary.ColumnCollection[1].AllowEditing = false;
                        //     GrdSummary.set_MergeRow(0, true);
                        //     GrdSummary.set_MergeRow(1, true);
                        //     GrdSummary.set_MergeCol(0, true);
                        //     GrdSummary.set_MergeCol(1, true);
                        //     GrdSummary.AutoSizeCols();
                        // }

                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                   SW.SetFunctionalrights("Training", "Skill Update");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdSummary.Rows = 1;
                    GrdSummary.Rows = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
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

        private void TbCntrlSkillUpdate_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCntrlSkillUpdate.SelectedTab.Text == "Edit")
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
            TxtsskillCategory.Clear();
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            TxtSEntryNo.Clear();
            TxtsskillCategory.Clear();
            FillGrid();
        }
        public void DisplayHeaderTable(String FlagType, String ProgramName,String Category)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectSkillUpdate("SelectHd", ProgramName, Category);
                if (DS.Rows.Count > 0)
                {
                    TxtDepartment.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Convert.ToString(DS.Rows[0]["Department"]));
                    TxtdeptCode.Text = Convert.ToString(DS.Rows[0]["Department"]);
                    TxtSkillCategory.Text = Convert.ToString(DS.Rows[0]["SkillCategory"]);
                    textBox2.Text = "1";
                    textBox3.Text = "2";
                    textBox4.Text = "3";
                    textBox5.Text = "4";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtSkill(String FlagType, String ProgramName,String SkillCategory )
        {
            DataTable dt = new DataTable();
            dt = BL.selectSkillUpdate("Process", TxtdeptCode.Text,SkillCategory);
            GrdSummary.Rows = 1;
            GrdSummary.Rows = 2;
            GrdSummary.FixedRows = 2;
            GrdSummary.Cols = 1;
            GrdSummary.Cols = 2;
            GrdSummary.FixedCols = 2;
            GrdSummary[0, 0] = "Employee Code";
            GrdSummary[1, 0] = "Employee Code";
            GrdSummary[0, 1] = "Employee Name";
            GrdSummary[1, 1] = "Employee Name";
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSummary.Rows += 1;
                    GrdSummary[GrdSummary.Rows - 1, 0] = Convert.ToString(dt.Rows[i]["EmployeeCode"]);
                    GrdSummary[GrdSummary.Rows - 1, 1] = Convert.ToString(dt.Rows[i]["EmployeeName"]);
                }
            }
            DataTable dtSkills = new DataTable();
            dtSkills = BL.selectSkillUpdate("Skills", TxtdeptCode.Text, SkillCategory);
            if (dtSkills.Rows.Count > 0)
            {
                for (int i = 0; i < dtSkills.Rows.Count; i++)
                {
                    GrdSummary.Cols += 1;
                    GrdSummary[0, GrdSummary.Cols - 1] = Convert.ToString(dtSkills.Rows[i]["SkillCategory"]);
                    GrdSummary[1, GrdSummary.Cols - 1] = Convert.ToString(dtSkills.Rows[i]["Skills"]);
                    GrdSummary.ColumnCollection[GrdSummary.Cols - 1].AllowEditing = true;
                    GrdSummary.ColumnCollection[GrdSummary.Cols - 1].Editor = textBox1;
                }
                GrdSummary.AllowMerging = AllowMergingEnum.FixedOnly;
                GrdSummary.AllowEditing = true;
                GrdSummary.ColumnCollection[0].AllowEditing = false;
                GrdSummary.ColumnCollection[1].AllowEditing = false;
                GrdSummary.set_MergeRow(0, true);
                GrdSummary.set_MergeRow(1, true);
                GrdSummary.set_MergeCol(0, true);
                GrdSummary.set_MergeCol(1, true);
                GrdSummary.AutoSizeCols();
            }
            DataTable Filldt = new DataTable();
            Filldt = BL.selectSkillUpdate("Selectdt", ProgramName, SkillCategory);
            if (Filldt.Rows.Count > 0)
            {
                for (int j = 2; j < GrdSummary.Rows; j++)
                {
                    for (int k = 2; k < GrdSummary.Cols; k++)
                    {

                        var Results = from row in Filldt.AsEnumerable()
                                      where ((row.Field<String>("Employee") == Convert.ToString(GrdSummary[j, 0])) &&
                                      (row.Field<string>("Category") == Convert.ToString(GrdSummary[0, k]))
                                          && (row.Field<String>("Skill") == Convert.ToString(GrdSummary[1, k])))
                                      select row;
                        DataTable found = new DataTable();
                        if (Results.Any())
                        {
                            found = Results.CopyToDataTable();
                        }
                        if (found.Rows.Count > 0)
                        {
                            GrdSummary[j, k] = Convert.ToString(found.Rows[0]["Rating"]);
                        }
                    }
                }
            }

        }
        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            FGrdProgram.Rows.Count = 1;
            Filldt = BL.selectSkillUpdate("Get",TxtSEntryNo.Text,TxtsskillCategory.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdProgram.Rows.Add();
                    FGrdProgram[FGrdProgram.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["Department"]);
                    FGrdProgram[FGrdProgram.Rows.Count - 1, 2] = Convert.ToString(Filldt.Rows[i]["DepartmentName"]);
                    FGrdProgram[FGrdProgram.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["SkillCategory"]);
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
                            if (FGrdProgram.ColSel == 6)
                            {

                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FGrdProgram[selectedRow, 1]));
                                DisplayHeaderTable("SelectHd", Convert.ToString(FGrdProgram[selectedRow, 1]), Convert.ToString(FGrdProgram[selectedRow, 3]));
                                DisplayDtSkill("SelectDt", Convert.ToString(FGrdProgram[selectedRow, 1]), Convert.ToString(FGrdProgram[selectedRow, 3]));
                                TbCntrlSkillUpdate.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                               SW.SetFunctionalrights("Training", "Skill Update");
                            }
                            else if (FGrdProgram.ColSel == 7)
                            {
                                StrAction = "Delete";
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.selectSkillUpdate("Delete", Convert.ToString(FGrdProgram[selectedRow, 1]), Convert.ToString(FGrdProgram[selectedRow, 3]));
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FGrdProgram.Rows.Count = 1;
                                    FGrdProgram.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                   SW.SetFunctionalrights("Training", "Skill Update");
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

        private void TxtDepartment_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SkillDepartment");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillUpdate");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepartment_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("SkillDepartment");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillUpdate");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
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

        private void TxtDepartment_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("SkillDepartment");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillUpdate");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtDepartment_Enter(object sender, EventArgs e)
        {
            lbldept.Visible = true;
        }

        private void TxtDepartment_Leave(object sender, EventArgs e)
        {
            lbldept.Visible = false;
        }

        private void textBox1_KeyDown(object sender, KeyEventArgs e)
        {
            int ch = e.KeyValue;
            if (ch != 1 || ch != 2 || ch != 3 || ch != 4)
            {
                e.Handled = true;
                //MessageBox.Show("Your Rating Should be within 5", SW.strCompanyName);
            }
        }

        private void GrdSummary_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdSummary.ColSel != 0 || GrdSummary.ColSel != 1)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number < 5)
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

        private void GrdSummary_KeyPressEdit(object sender, KeyPressEditEventArgs e)
        {
            if (GrdSummary.ColSel != 0 || GrdSummary.ColSel != 1)
            {
                int number;
                if (int.TryParse(e.KeyChar.ToString(), out number))
                {
                    if (number < 5)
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

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SkillDepartments");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillUpdate");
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
                    Callsearch("SkillDepartments");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillUpdate");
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
                    Callsearch("SkillDepartments");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SkillUpdate");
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

        private void GrdSummary_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdSummary.Row;
            int SelectedCol = GrdSummary.Col;
            if (e.KeyCode == Keys.Delete)
            {
                if (GrdSummary.ColSel != 0 && GrdSummary.ColSel != 1)
                {
                    if (Convert.ToString(GrdSummary[selectedRow, 1]) != "")
                    {
                        //DTPs.CustomFormat = null;
                        GrdSummary[selectedRow, SelectedCol] = "";
                    }
                }
            }
        }

        private void TxtSEntryNo_DragDrop(object sender, DragEventArgs e)
        {

        }
    }
}
