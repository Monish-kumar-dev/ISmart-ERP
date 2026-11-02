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
    public partial class FrmEmployeeOperationMapping : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult,ErrorResult;
        DataTable dt = new DataTable();
        public FrmEmployeeOperationMapping()
        {
            InitializeComponent();
        }

        private void FrmEmployeeOperationMapping_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("HR", "Employee Operation Mapping");
            DtpPeriodFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DtpPeriodTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void DtpPeriodTo_ValueChanged(object sender, EventArgs e)
        {
            if (DtpPeriodFrom.Text != "")
            {
                if (SW.EntryDtChk("To Date", Convert.ToDateTime(DtpPeriodFrom.Text), Convert.ToDateTime(DtpPeriodTo.Text), "From Date") == false)
                {
                    DtpPeriodTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    DtpPeriodTo.Focus();
                }
            }
        }

        private void DtpPeriodFrom_ValueChanged(object sender, EventArgs e)
        {
            if (DtpPeriodTo.Text != "")
            {
                if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(DtpPeriodTo.Text), Convert.ToDateTime(DtpPeriodFrom.Text), "To Date") == false)
                {
                    DtpPeriodFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    DtpPeriodFrom.Focus();
                }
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "OperationGroupSkill":
                        SW.SWComSearch("TrainingCallSearch", "OperationGroupSkill", "OperationGroupSkill", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Participants":
                        SW.SWComSearch("TrainingCallSearch", "OperationEmployee", "Participants", "", "", "", "", "", "", "", "", "");
                        break;

                    case "OperationGroup":
                        SW.SWComSearch("TrainingCallSearch", "OperationEmp", "OperationGroup", "", "", "", "", "", "", "", "", "");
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
                    case "OperationGroupSkill":
                        TxtOperationCode.Text = FrmViewNew.listvar;
                        TxtoperationName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Participants":
                        int RowCount = FlxEmployeeOperation.Rows;
                        RowCount = FlxEmployeeOperation.Rows;
                        if ((FlxEmployeeOperation.Row + 1) == RowCount)
                        {
                            if (SW.SWFlexGridCheckReapted(FlxEmployeeOperation, FrmViewNew.listvar, 1))
                            {
                                RowCount = FlxEmployeeOperation.Rows;
                                FlxEmployeeOperation[RowCount - 1, 1] = FrmViewNew.listvar;
                                FlxEmployeeOperation[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                                String Department=SW.SWGet_Name("DepartmentCode", "Tbl_employeeMaster", "EmployeeCode", FrmViewNew.listvar);
                                String Designation = SW.SWGet_Name("DesignationCode", "Tbl_employeeMaster", "EmployeeCode", FrmViewNew.listvar);
                                FlxEmployeeOperation[RowCount - 1, 3] = SW.SWGet_Name("DepartmentName", "Tbl_departmentmaster", "DepartmentCode", Department);
                                FlxEmployeeOperation[RowCount - 1, 4] = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", Designation);
                                FlxEmployeeOperation[RowCount - 1, 5] = SW.SWGet_Name("EmployeeCategory", "Tbl_employeeMaster", "EmployeeCode", FrmViewNew.listvar);
                            }
                            else
                            {
                                MessageBox.Show("This Employee Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            int selectedRow = FlxEmployeeOperation.Row;
                            if (SW.SWFlexGridCheckReapted(FlxEmployeeOperation, FrmViewNew.listvar, 1))
                            {
                                FlxEmployeeOperation[selectedRow, 1] = FrmViewNew.listvar;
                                FlxEmployeeOperation[selectedRow, 2] = FrmViewNew.ListSubVar;
                                String Department = SW.SWGet_Name("DepartmentCode", "Tbl_employeeMaster", "EmployeeCode", FrmViewNew.listvar);
                                String Designation = SW.SWGet_Name("DesignationCode", "Tbl_employeeMaster", "EmployeeCode", FrmViewNew.listvar);
                                FlxEmployeeOperation[selectedRow, 3] = SW.SWGet_Name("DepartmentName", "Tbl_departmentmaster", "DepartmentCode", Department);
                                FlxEmployeeOperation[selectedRow, 4] = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", Designation);
                                FlxEmployeeOperation[selectedRow, 5] = SW.SWGet_Name("EmployeeCategory", "Tbl_employeeMaster", "EmployeeCode", FrmViewNew.listvar);
                            }
                            else
                            {
                                MessageBox.Show("This Employee Already Exists", SW.strCompanyName);
                            }
                        }
                        SW.SWRowHeaderNocomp(FlxEmployeeOperation);
                        break;
                    case "OperationGroup":
                        TxtOp.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                Insert(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                Insert(StrFlagtype);
            }
        }
        private void Insert(String FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Operation", typeof(string)));
            DtData.Columns.Add(new DataColumn("PeriodFrom", typeof(DateTime)));
            DtData.Columns.Add(new DataColumn("PeriodTo", typeof(DateTime)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 1; i < FlxEmployeeOperation.Rows; i++)
            {
                DRow = DtData.NewRow();
                DRow["Operation"] = TxtOperationCode.Text;
                DRow["PeriodFrom"] = Convert.ToDateTime(DtpPeriodFrom.Text);
                DRow["PeriodTo"] = Convert.ToDateTime(DtpPeriodTo.Text);
                DRow["EmployeeCode"] = Convert.ToString(FlxEmployeeOperation[i, 1]);
                DRow["SlNo"] = Convert.ToInt64(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


 


            DtInsert = BL.InsertEmployeeOperationMapping(SWOT_MFG.MdlAuto.StrUserName, MdlAuto.SystemIP, FlagType, DtAllocate, TxtOperationCode.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlxEmployeeOperation.Rows = 1;
                FlxEmployeeOperation.Rows = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Employee Operation Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        //private void FillGrid()
        //{
           
        //}

        private void TxtoperationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("OperationGroupSkill");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Employeeoperation");
                    FrmV.Show(this);
                }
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
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("OperationGroupSkill");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Employeeoperation");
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

        private void TxtoperationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("OperationGroupSkill");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Employeeoperation");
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

        private void TxtoperationName_Enter(object sender, EventArgs e)
        {
            LblOpHlp.Visible = true;
        }

        private void TxtoperationName_Leave(object sender, EventArgs e)
        {
            LblOpHlp.Visible = false;
        }

        private void FlxEmployeeOperation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (FlxEmployeeOperation.RowSel >= 1)
                {
                    if (FlxEmployeeOperation.MouseRow > 0)
                    {
                        if (FlxEmployeeOperation.ColSel == 1)
                        {
                            Callsearch("Participants");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Employeeoperation");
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

        private void FlxEmployeeOperation_KeyDown(object sender, KeyEventArgs e)
        {
            if (FlxEmployeeOperation.RowSel >= 1)
            {
                if (FlxEmployeeOperation.MouseRow > 0)
                {
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                    }
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Participants");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Employeeoperation");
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
                            int selectedRow = FlxEmployeeOperation.Row;
                            if (FlxEmployeeOperation.Rows > 1)
                            {
                                SW.C1RowDeleteNew(FlxEmployeeOperation);
                                SW.SWRowHeaderNocomp(FlxEmployeeOperation);
                            }
                        }
                    }
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = FlxEmployeeOperation.RowSel;
                        int Col = FlxEmployeeOperation.ColSel;
                        FlxEmployeeOperation.Clear(ClearFlags.Content, Row, Col);
                    }
                    else if (e.KeyCode == Keys.F3)
                    {
                        SW.C1RowInsert(FlxEmployeeOperation);
                        SW.SWRowHeaderNocomp(FlxEmployeeOperation);
                    }
                    else if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWFlexLastColRowGen(FlxEmployeeOperation, FlxEmployeeOperation.Cols, 13);
                    }
                }
                SW.SWRowHeaderNocomp(FlxEmployeeOperation);
            }
        }

        private void FlxEmployeeOperation_Enter(object sender, EventArgs e)
        {
            
        }

        private void FlxEmployeeOperation_EnterCell(object sender, EventArgs e)
        {
            if (FlxEmployeeOperation.ColSel == 1)
            {
                LblHelp1.Visible = true;
            }
            if (FlxEmployeeOperation.Rows > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;
            }
            LblInsRow.Visible = true;

        }

        private void FlxEmployeeOperation_LeaveCell(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
            LblInsRow.Visible = false;
            LblDelRow.Visible = false;
        }

        public void FillGrid()
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectOperationEmp("FillGrid", "");
            //GrdEmployee.Rows = 1;
            //GrdEmployee.Rows = 2;
            if (Dt.Rows.Count > 0)
            {

                //GrdGrade.AutoGenerateColumns = false;
                GrdEmployee.DataSource = Dt;
                SW.SWRowHeaderNocomp(GrdEmployee);

                //for (int i = 0; i < Dt.Rows.Count; i++)
                //{
                //    GrdEmployee.Rows = GrdEmployee.Rows + 1;
                //    GrdEmployee[i + 1, 1] = Dt.Rows[i]["Operation"];
                //    GrdEmployee[i + 1, 2] = Dt.Rows[i]["PeriodFrom"];
                //    GrdEmployee[i + 1, 3] = Dt.Rows[i]["PeriodTo"];
                //}
            }
            
        }

        public void FillGrid1()
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectOperationEmp("FillGrid", "");
            if (Dt.Rows.Count > 0)
            {
                GrdEmployee.DataSource = Dt;
                SW.SWRowHeaderNocomp(GrdEmployee);
 
            }

        }

        private void TxtOp_TextChanged(object sender, EventArgs e)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectOperationEmp("FillGrid1", TxtOp.Text);
            //GrdEmployee.Rows = 1;
            //GrdEmployee.Rows = 2;
            if (Dt.Rows.Count > 0)
            {
                //GrdEmployee.AutoGenerateColumns = false;
                GrdEmployee.DataSource = Dt;
                SW.SWRowHeaderNocomp(GrdEmployee);


                //for (int i = 0; i < Dt.Rows.Count; i++)
                //{
                //    GrdEmployee.Rows = GrdEmployee.Rows + 1;
                //    GrdEmployee[i + 1, 1] = Dt.Rows[i]["Operation"];
                //    GrdEmployee[i + 1, 2] = Dt.Rows[i]["PeriodFrom"];
                //    GrdEmployee[i + 1, 3] = Dt.Rows[i]["PeriodTo"];
                //}
            }
            
        }

        private void TbCntrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCntrl.SelectedTab.Text == "Edit")
            {
                FillGrid();
                FlxEmployeeOperation.Rows = 1;
                FlxEmployeeOperation.Rows = 2;
                TxtOperationCode.Clear();
                TxtoperationName.Clear();
            }
        }

        private void GrdEmployee_Click(object sender, EventArgs e)
        {
            if (GrdEmployee.MouseRow > 0)
            {
                int CurrentRow = GrdEmployee.Row;
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(GrdEmployee[CurrentRow, 1]) != "" || Convert.ToString(GrdEmployee[CurrentRow, 1]) != null)
                    {
                        if (GrdEmployee.ColSel == 4)
                        {
                            SW.SetFunctionalrights("HR", "Employee Operation Mapping");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";

                            DataTable Dt = new DataTable();
                            Dt = BL.SelectOperationEmp("TextChanged", Convert.ToString(GrdEmployee[CurrentRow, 1]));

                            TxtOperationCode.Text = Convert.ToString(GrdEmployee[CurrentRow, 1]);
                            TxtoperationName.Text = SW.SWGet_Name("OperationName", "viwoperation", "OperationGroupCode", TxtOperationCode.Text);
                            DtpPeriodFrom.Text = Convert.ToString(GrdEmployee[CurrentRow, 2]);
                            DtpPeriodTo.Text = Convert.ToString(GrdEmployee[CurrentRow, 3]);
                           
                            FlxEmployeeOperation.Rows = 1;
                            //FlxEmployeeOperation.Rows = 2;
                            if (Dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < Dt.Rows.Count; i++)
                                {
                                    FlxEmployeeOperation.Rows = FlxEmployeeOperation.Rows + 1;
                                    FlxEmployeeOperation[i + 1, 1] = Convert.ToString(Dt.Rows[i]["EmployeeCode"]);
                                    FlxEmployeeOperation[i + 1, 2] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(FlxEmployeeOperation[i + 1, 1]));
                                    //FlxEmployeeOperation[i + 1, 3] = SW.SWGet_Name("DepartmentCode", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(FlxEmployeeOperation[i + 1, 1]));
                                    //FlxEmployeeOperation[i + 1, 4] = SW.SWGet_Name("DesignationCode", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(FlxEmployeeOperation[i + 1, 1]));
                                    //FlxEmployeeOperation[i + 1, 5] = SW.SWGet_Name("EmployeeCategory", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(FlxEmployeeOperation[i + 1, 1]));

                                    String Department = SW.SWGet_Name("DepartmentCode", "Tbl_employeeMaster", "EmployeeCode", Convert.ToString(Dt.Rows[i]["EmployeeCode"]));
                                    String Designation = SW.SWGet_Name("DesignationCode", "Tbl_employeeMaster", "EmployeeCode", Convert.ToString(Dt.Rows[i]["EmployeeCode"]));
                                    FlxEmployeeOperation[i + 1, 3] = SW.SWGet_Name("DepartmentName", "Tbl_departmentmaster", "DepartmentCode", Department);
                                    FlxEmployeeOperation[i + 1, 4] = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", Designation);
                                    FlxEmployeeOperation[i + 1, 5] = SW.SWGet_Name("EmployeeCategory", "Tbl_employeeMaster", "EmployeeCode", Convert.ToString(Dt.Rows[i]["EmployeeCode"]));
                                }
                            }
                            SW.SWRowHeaderNocomp(FlxEmployeeOperation);
                            TbCntrl.SelectedTab = Tbadd;
                            SW.SWFormButtonStatus(this, "Update");
                            //GrdEmployee.Col = 1;
                        }
                        else if (GrdEmployee.ColSel == 5)
                        {
                            SW.SetFunctionalrights("HR", "Employee Operation Mapping");
                            StrAction = "Delete";
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectOperationEmp("Delete", Convert.ToString(GrdEmployee[CurrentRow, 1]));
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                    SW.SWCntrlsClear(this);
                                    GrdEmployee.Rows = GrdEmployee.Rows + 1;
                                    FillGrid();

                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                   
                            GrdEmployee.Col = 1;
                        }
                    }
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            TxtoperationName.Clear();
            TxtOperationCode.Clear();
            //FlxEmployeeOperation.Rows = 0;
            FlxEmployeeOperation.Rows = 1;
            FlxEmployeeOperation.Rows = 2;
            DtpPeriodFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DtpPeriodTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void TxtOp_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("OperationGroup");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Employeeoperation");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOp_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("OperationGroup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Employeeoperation");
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

        private void TxtOp_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("OperationGroup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Employeeoperation");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Btnshowall_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            DataTable Dt = new DataTable();
            //TxtOp.Clear();
            Dt = BL.SelectOperationEmp("Showall", "");
            //GrdEmployee.Rows = 1;
            if (Dt.Rows.Count > 0)
            {

                //GrdEmployee.AutoGenerateColumns = false;
                GrdEmployee.DataSource = Dt;
                SW.SWRowHeaderNocomp(GrdEmployee);

                //for (int i = 0; i < Dt.Rows.Count; i++)
                //{
                //    GrdEmployee.Rows = GrdEmployee.Rows + 1;
                //    GrdEmployee[i + 1, 1] = Convert.ToString(Dt.Rows[i]["Operation"]);
                //    GrdEmployee[i + 1, 2] = Convert.ToString(Dt.Rows[i]["PeriodFrom"]);
                //    GrdEmployee[i + 1, 3] = Convert.ToString(Dt.Rows[i]["PeriodTo"]);
                //}
            }
            
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Process.Start("calc");
        }

    }
}
