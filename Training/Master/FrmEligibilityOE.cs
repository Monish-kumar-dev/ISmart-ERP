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
    public partial class FrmEligibilityOE : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;


        public FrmEligibilityOE()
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
                    if (MessageBox.Show(" Do you want to " + StrAction + " the Details? ", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ChangeRecord(String StrAction)
        {
            String StrFlagType = "";
            if (StrAction == "Save")
            {
                StrFlagType = "Insert";
                InsertTable(StrFlagType);
            }
            else if (StrAction == "Update")
            {
                StrFlagType = "Update";
                InsertTable(StrFlagType);
            }
        }
        public void InsertTable(String FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;

            DataTable DtDataop = new DataTable();
            DataTable DtAllocateOp = new DataTable();
            DataRow DRowOp = null;


            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("Description", typeof(String)));
            DtData.Columns.Add(new DataColumn("Level", typeof(String)));

            for (int i = 1; i < GridCapability.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["SlNo"] = i;
                DRow["Description"] = Convert.ToString(GridCapability[i, 1]);
                DRow["Level"] = Txtlevel.Text;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtDataop.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtDataop.Columns.Add(new DataColumn("OpCode", typeof(String)));
            DtDataop.Columns.Add(new DataColumn("Level", typeof(String)));

            for (int i = 1; i < Flxoperation.Rows; i++)
            {
                DRowOp = DtDataop.NewRow();
                DRowOp["SlNo"] = i;
                DRowOp["OpCode"] = Convert.ToString(Flxoperation[i, 1]);
                DRowOp["Level"] = Txtlevel.Text;
                DtDataop.Rows.Add(DRowOp);
                DtAllocateOp = DtDataop;
            }

            DataTable dt = new DataTable();

            dt = BL.SelectCapability(MdlAuto.StrUserName, MdlAuto.SystemIP, SW.SWDateNow(), Txtlevel.Text, FlagType, DtAllocate, DtAllocateOp);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SetFunctionalrights("Training", "Level Master");
                Flxoperation.Rows = 1;
                Flxoperation.Rows = 2;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
            GridCapability.Rows.Count = 1;
            GridCapability.Rows.Count = 2;
            SW.SWRowHeaderNocomp(GridCapability);

        }

        private void TbCntrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCntrl.SelectedTab.Text == "Edit ")
            {
                
                GrdEligibility.Rows.Count = 1;
                GrdEligibility.Rows.Count = 2;
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, "Cancel");
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid();

                SW.SWRowHeaderNocomp(GrdEligibility);
                TxtFromdate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                GridCapability.Rows.Count = 1;
                GridCapability.Rows.Count = 2;
            }
            else
            {
                if (StrAction == "Cancel")
                {

                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }

                 
            }
        }
        public void FillGrid()
        {
            GrdEligibility.Rows.Count = 1;

            DataTable dt = new DataTable();

            dt = BL.SelectOE("", "FillGrid", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdEligibility.Rows.Add();
                    //GrdEligibility[i + 1, 0] = dt.Rows[i]["SlNo"].ToString();
                    GrdEligibility[i + 1, 1] = dt.Rows[i]["Level"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdEligibility);
            }
        }

        private void FrmEligibilityOE_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Level Master");
            GridCapability.Rows.Count = 2;
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWRowHeaderNocomp(GrdEligibility);
            //GridCapability.AllowEditing = false;
            TxtFromdate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            SW.SWRowHeaderNocomp(Flxoperation);

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Training", "Level Master");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                Txtlevel.Clear();
                GridCapability.Rows.Count = 1;
                GridCapability.Rows.Count = 2;
                Flxoperation.Rows = 1;
                Flxoperation.Rows = 2;
            }

        }
        public void DisplayDtTable(String Userlevel,String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectOE(Userlevel, "SelectDt", "", "");
            GridCapability.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridCapability.Rows.Add();
                    GridCapability[GridCapability.Rows.Count - 1, 0] = Convert.ToString(dt.Rows[i]["SlNo"]);
                    GridCapability[GridCapability.Rows.Count - 1, 1] = Convert.ToString(dt.Rows[i]["Description"]);
                }
                SW.SWRowHeaderNocomp(GridCapability);
            }
        }
        public void DisplayDtOpTable(String Userlevel, String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectOE(Userlevel, "SelectDtop", "", "");
            Flxoperation.Rows = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    Flxoperation.Rows += 1;
                    Flxoperation[Flxoperation.Rows - 1, 0] = Convert.ToString(dt.Rows[i]["SlNo"]);
                    Flxoperation[Flxoperation.Rows - 1, 1] = Convert.ToString(dt.Rows[i]["OpCode"]);
                    Flxoperation[Flxoperation.Rows - 1, 2] = SW.SWGet_Name("OperationName", "ViwOperation", "OperationGroupCode", Convert.ToString(dt.Rows[i]["OpCode"]));
                }
                SW.SWRowHeaderNocomp(Flxoperation);
            }
        }
        private void BtnGet_Click(object sender, EventArgs e)
        {
            
        }

        public void FillGrid1(String Event)
        {

            DataTable dt = new DataTable();

            if (Event == "Fill")
            {
                dt = BL.SelectOE(TxtLvl.Text, "Select", TxtFromdate.Text, TxtTo.Text);
            }
            else if (Event == "Textchanged")
            {
                dt = BL.SelectOE(TxtLvl.Text, "Select", TxtFromdate.Text, TxtTo.Text);
            }
            else if (Event == "Show")
            {
                dt = BL.SelectOE("", "Show", "", "");
            }
            FillData(dt, Event);
        }

        private void Btnshowall_Click(object sender, EventArgs e)
        {
           
        }

        private void GridCapability_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F2)
                {

                    SW.C1RowDeleteNew(GridCapability);
                    SW.SWRowHeaderNocomp(GridCapability);

                }
                else if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(GridCapability);
                    SW.SWRowHeaderNocomp(GridCapability);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(GridCapability, GridCapability.Cols.Count, 13);
                    SW.SWRowHeaderNocomp(GridCapability);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEligibility_MouseClick(object sender, MouseEventArgs e)
        {
         
            int selectedRow = GrdEligibility.Row;
            if (selectedRow >= 1)
            {
                if (Convert.ToString(GrdEligibility[selectedRow, 1]) != "")
                {

                    if (GrdEligibility.ColSel == 2)
                    {

                        SW.SetFunctionalrights("Training", "Level Master");
                        StrAction = "Update";
                        Txtlevel.Text = Convert.ToString(GrdEligibility[selectedRow, 1]); 
                        DisplayDtTable(Convert.ToString(GrdEligibility[selectedRow, 1]), "SelectDt");
                        DisplayDtOpTable(Convert.ToString(GrdEligibility[selectedRow, 1]), "SelectDtop");
                        SW.SWFormButtonStatus(this, "Update");

                        TbCntrl.SelectedTab = Add;
                        GrdEligibility.Col = 1;
                        TxtFromdate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

                    }
                    else if (GrdEligibility.ColSel == 3)
                    {

                        SW.SetFunctionalrights("Training", "Level Master");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        GrdEligibility.Col = 1;
                        if (SW.ChkReverseData("This Level", "Tbl_QuestionPreparationHD", "SType", Convert.ToString(GrdEligibility[selectedRow, 1]), "", "", "Question Preparation"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectOE("", "Delete", Convert.ToString(GrdEligibility[selectedRow, 1]), "");

                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid();
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                GrdEligibility.Rows.Count = 1;
                                GrdEligibility.Rows.Count = 2;
                                GrdEligibility.Rows.Fixed = 2;
                                FillGrid();
                                TxtFromdate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            }
                        }
                    }


                }
                 
            }
        }
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Level":
                        SW.SWComSearch("LevelCallSearch", "LEVELNEW", "Level", "", "", "", "", "", "", "", "", "");
                        break;
                    case "OperationAll":
                        SW.SWComSearch("TrainingCallSearch", "OperationAll", "OperationAll", "", "", "", "", "", "", "", "", "");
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

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Level":
                    TxtLvl.Text = FrmViewNew.listvar;
                    break;
                case "OperationAll":
                      int RowCount = Flxoperation.Rows;
                      RowCount = Flxoperation.Rows;
                      if ((Flxoperation.Row + 1) == RowCount)
                        {
                            if (SW.SWFlexGridCheckReapted(Flxoperation, FrmViewNew.listvar, 1))
                            {
                                RowCount = Flxoperation.Rows;
                                Flxoperation[RowCount - 1, 1] = FrmViewNew.listvar;
                                Flxoperation[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Operation Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            int selectedRow = Flxoperation.Row;
                            if (SW.SWFlexGridCheckReapted(Flxoperation, FrmViewNew.listvar, 1))
                            {
                                Flxoperation[selectedRow, 1] = FrmViewNew.listvar;
                                Flxoperation[selectedRow, 2] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Operation Already Exists", SW.strCompanyName);
                            }
                        }
                      SW.SWRowHeaderNocomp(Flxoperation);
                    break;
            }

        }

        private void TxtLvl_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Level");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EligibilityOE");
            FrmV.ShowDialog(this);
        }

        private void TxtLvl_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Level");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EligibilityOE");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtLvl_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Level");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EligibilityOE");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtFromDt_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromdate.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFromdate.Text), "ToDate") == false)
                        {
                            TxtFromdate.Text = "";
                            TxtFromdate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFromdate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromdate.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromdate.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFromdate.Text), "ToDate") == false)
                        {
                            TxtFromdate.Text = "";
                            TxtFromdate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromdate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFromdate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromdate.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillData(DataTable dt, String Event)
        {
            try
            {
                GrdEligibility.Rows.Count = 1;

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdEligibility.Rows.Add();
                        //GrdEligibility[i + 1, 0] = dt.Rows[i]["SlNo"].ToString();
                        GrdEligibility[i + 1, 1] = dt.Rows[i]["Level"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GrdEligibility);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnGet_Click_1(object sender, EventArgs e)
        {
            FillGrid1("Textchanged");
        }

        private void BtnShowAll_Click_1(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FillGrid1("Show");
        }

        private void Txtlevel_Validated(object sender, EventArgs e)
        {
            if (Txtlevel.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatDataTwo("Tbl_EligibilityOEHd", "Level", Txtlevel.Text, "1", "1") == false)
                    {
                        Txtlevel.Text = "";
                        Txtlevel.Focus();
                    }
                }
            }
        }

        private void Flxoperation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (Flxoperation.RowSel >= 1)
                {
                    if (Flxoperation.MouseRow > 0)
                    {
                        if (Flxoperation.ColSel == 2)
                        {
                            Callsearch("OperationAll");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EligibilityOE");
                            FrmV.Show(this);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Flxoperation_KeyDown(object sender, KeyEventArgs e)
        {
            if (Flxoperation.RowSel >= 1)
            {
                if (Flxoperation.MouseRow > 0)
                {
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                    }
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("OperationAll");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EligibilityOE");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                    if (e.KeyCode == Keys.F2)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            int selectedRow = Flxoperation.Row;
                            if (Flxoperation.Rows > 1)
                            {
                                SW.C1RowDeleteNew(Flxoperation);
                                SW.SWRowHeaderNocomp(Flxoperation);
                            }
                        }
                    }
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = Flxoperation.RowSel;
                        int Col = Flxoperation.ColSel;
                        Flxoperation.Clear(ClearFlags.Content, Row, Col);
                    }
                    else if (e.KeyCode == Keys.F3)
                    {
                        SW.C1RowInsert(Flxoperation);
                        SW.SWRowHeaderNocomp(Flxoperation);
                    }
                    else if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWFlexLastColRowGen(Flxoperation, Flxoperation.Cols, 13);
                    }
                }
                SW.SWRowHeaderNocomp(Flxoperation);
            }
        }


       
          
    }
}
