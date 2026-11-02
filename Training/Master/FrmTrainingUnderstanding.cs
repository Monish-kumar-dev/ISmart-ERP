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
    public partial class FrmTrainingUnderstanding : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmTrainingUnderstanding()
        {
            InitializeComponent();
        }
        private void FrmTrainingUnderstanding_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Training UnderStanding");
            CodeGen();
            DTPEnt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTPEnt.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTPEnt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

            DtInsert = BL.InsertTrainingUnderstanding(TxtEntryNo.Text + "/" + TxtAccyear.Text, DTPEnt.Text, TxtAccyear.Text, _intIncNo.ToString(), TxtPrgmName.Text, TxtplanDate.Text, TxtEmpCode.Text,TxtFeedback.Text, MdlAuto.StrUserName, FlagType,TxtBatchNo.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Training UnderStanding");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                label4.Visible = false;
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
            Filldt = BL.selectTrainingUnderstanding("Fill", "", "", "", DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["ProgramName"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 4] = Convert.ToString(Filldt.Rows[i]["EmployeeName"]);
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
                    _intIncNo = SW.SWGetMaxCode1("Tbl_TrainingUnderstanding", "IncNo", "1", "1", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear);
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
                    case "ParticipatedEmployee":
                        SW.SWComSearch("TrainingCallSearch", "ParticipatedEmployee", "ParticipatedEmployee", TxtPrgmName.Text, "", "", "", "", "", "", "", "");
                        break;
                    case "EmployeePendingPrograms":
                        SW.SWComSearch("TrainingCallSearch", "EmployeePendingPrograms", "EmployeePendingPrograms", TxtEmpCode.Text, TxtBatchNo.Text, "", "", "", "", "", "", "");
                        break;
                    case "TrainingEntry":
                        SW.SWComSearch("TrainingCallSearch", "TrainingEntry", "TrainingEntry", "", "", "", "", "", "", "", "", "");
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
                    case "ParticipatedEmployee":
                        TxtEmpCode.Text = FrmViewNew.listvar;
                        TxtEmployeeName.Text = FrmViewNew.ListSubVar;
                        TxtBatchNo.Text = FrmViewNew.ListSubVar1;
                        break;
                    case "EmployeePendingPrograms":
                        TxtPrgmName.Text = FrmViewNew.listvar;
                        TxtplanDate.Text = FrmViewNew.ListSubVar;
                        break;
                    case "TrainingEntry":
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
                    SW.SetFunctionalrights("Training", "Training UnderStanding");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    label4.Visible = false;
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

        private void TxtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ParticipatedEmployee");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingUnderstanding");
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
                    Callsearch("ParticipatedEmployee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingUnderstanding");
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
                    Callsearch("ParticipatedEmployee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingUnderstanding");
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
            LblHlp.Visible = true;
        }

        private void TxtEmployeeName_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
        }

        private void TxtPrgmName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EmployeePendingPrograms");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingUnderstanding");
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
                    Callsearch("EmployeePendingPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingUnderstanding");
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
                    Callsearch("EmployeePendingPrograms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingUnderstanding");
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
            label5.Visible = true;
        }

        private void TxtPrgmName_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
            if (TxtPrgmName.Text != "")
            {
                label4.Visible = true;
                label4.Text = TxtPrgmName.Text;
            }
            else
            {
                label4.Visible = false;
            }
        }
         public void DisplayHeaderTable(String FlagType, String ProgramName)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectTrainingUnderstanding("SelectHd", "", ProgramName, "", DTP1.Text, DTP2.Text);
                if (DS.Rows.Count > 0)
                {
                    DTPEnt.Text = Convert.ToDateTime(DS.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                    TxtPrgmName.Text = Convert.ToString(DS.Rows[0]["ProgramName"]);
                    TxtEmpCode.Text = Convert.ToString(DS.Rows[0]["EmployeeCode"]);
                    TxtAccyear.Text = Convert.ToString(DS.Rows[0]["AccountYear"]);
                    TxtEmployeeName.Text = Convert.ToString(DS.Rows[0]["employeename"]);
                    TxtplanDate.Text= Convert.ToDateTime(DS.Rows[0]["PlanDate"]).ToString("dd/MM/yyyy");
                    TxtFeedback.Text = Convert.ToString(DS.Rows[0]["Feedback"]);
                    TxtBatchNo.Text = Convert.ToString(DS.Rows[0]["BatchNo"]);
                    if(TxtPrgmName.Text!="")
                    {
                        label4.Visible=true;
                        label4.Text=TxtPrgmName.Text;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
                            if (FlxParticipants.ColSel == 5)
                            {

                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlxParticipants[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = sps[0];
                                DisplayHeaderTable("SelectHd", Convert.ToString(FlxParticipants[selectedRow, 1]));
                                tabControl1.SelectedTab = TbAdd;
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Training", "Training UnderStanding");
                            }
                            else if (FlxParticipants.ColSel == 6)
                            {
                                StrAction = "Delete";
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteTrainingUnderstanding("Delete", "", Convert.ToString(FlxParticipants[selectedRow, 1]), "", DTP1.Text, DTP2.Text);
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FlxParticipants.Rows.Count = 1;
                                    FlxParticipants.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    SW.SetFunctionalrights("Training", "Training UnderStanding");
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

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        { 
            try
            {
                Callsearch("TrainingEntry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingUnderstanding");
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
                    Callsearch("TrainingEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingUnderstanding");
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
                    Callsearch("TrainingEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TrainingUnderstanding");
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
             LblSHlp.Visible=true;
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            LblSHlp.Visible = false;
        }

        private void TxtPrgmName_TextChanged(object sender, EventArgs e)
        {
            if (TxtPrgmName.Text != "")
            {
                label4.Visible = true;
                label4.Text = TxtPrgmName.Text;
            }
            else
            {
                label4.Visible = false;
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            TxtSEntryNo.Clear();
            FillGrid();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            TxtSEntryNo.Clear();
            FillGrid();
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            FlxParticipants.Rows.Count = 1;
            Filldt = BL.selectTrainingUnderstanding("Get", "", TxtSEntryNo.Text, "", DTP1.Text, DTP2.Text);
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxParticipants.Rows.Add();
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["EntryNo"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntDate"]).ToString("dd/MM/yyyy");
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["ProgramName"]);
                    FlxParticipants[FlxParticipants.Rows.Count - 1, 4] = Convert.ToString(Filldt.Rows[i]["employeename"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxParticipants);
        }
        
    }
}
