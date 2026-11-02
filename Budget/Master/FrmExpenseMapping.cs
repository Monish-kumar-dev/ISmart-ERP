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
    public partial class FrmExpenseMapping : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmExpenseMapping()
        {
            InitializeComponent();
        }

        private void FrmExpenseMapping_Load(object sender, EventArgs e)
        {

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "AccountCode":
                        SW.SWComSearch("BudgetCallSearch", "AccountCode", "AccountCode", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Department":
                        SW.SWComSearch("BudgetCallSearch", "Department", "Department", "", "", "", "", "", "", "", "", "");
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
                    case "AccountCode":
                        TxtAccCode.Text = FrmViewNew.listvar;
                        TxtAccName.Text = FrmViewNew.ListSubVar;
                        CodeGen();
                        break;
                    case "Department":
                        TxtDeptCode.Text = FrmViewNew.listvar;
                        TxtDeptName.Text = FrmViewNew.ListSubVar;
                        FillGrid();
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDeptName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExpenseMapping");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDeptName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExpenseMapping");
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

        private void TxtDeptName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExpenseMapping");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDeptName_Enter(object sender, EventArgs e)
        {
            LblDeptHlp.Visible = true;
        }

        private void TxtDeptName_Leave(object sender, EventArgs e)
        {
            LblDeptHlp.Visible = false;
        }

        private void TxtAccName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AccountCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExpenseMapping");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("AccountCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExpenseMapping");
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

        private void TxtAccName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("AccountCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ExpenseMapping");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtAccName_Enter(object sender, EventArgs e)
        {
            LblAccCode.Visible = true;
        }

        private void TxtAccName_Leave(object sender, EventArgs e)
        {
            LblAccCode.Visible = false;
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
        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    _intIncNo = SW.SWGetMaxCode1("Tbl_ExpenseMapping", "IncNo", "1", "1", "1", "1");
                    if (TxtAccCode.Text != "")
                    {
                        txtexpensecode.Text = TxtAccCode.Text.Substring(0, 1) + Convert.ToString(String.Format("{0:D7}", _intIncNo));
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void InsertTable(String FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DtInsert = BL.InsertExpenseMapping(TxtDeptCode.Text, SWOT_MFG.MdlAuto.StrUserName, MdlAuto.SystemIP, FlagType, TxtExpenseName.Text, txtexpensecode.Text,TxtAccCode.Text,_intIncNo.ToString());
            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Budget", "Budget Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                GrdTrial.Rows=1;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            GrdTrial.Rows = 1;
            Filldt = BL.InsertExpenseMapping(TxtDeptCode.Text, SWOT_MFG.MdlAuto.StrUserName, MdlAuto.SystemIP, "SelectHD", TxtExpenseName.Text, txtexpensecode.Text, TxtAccCode.Text, _intIncNo.ToString());
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    GrdTrial.Rows += 1;
                    GrdTrial[GrdTrial.Rows - 1, 1] = Convert.ToString(Filldt.Rows[i]["ExpenseNo"]);
                    GrdTrial[GrdTrial.Rows - 1, 2] = Convert.ToString(Filldt.Rows[i]["ExpenseName"]);
                    GrdTrial[GrdTrial.Rows - 1, 3] = Convert.ToString(Filldt.Rows[i]["AccountCode"]);
                    GrdTrial[GrdTrial.Rows - 1, 4] = Convert.ToString(Filldt.Rows[i]["AccName"]);
                    GrdTrial[GrdTrial.Rows - 1, 7] = Convert.ToString(Filldt.Rows[i]["DepartmentCode"]);
                }
            }
            GrdTrial.AutoSizeCols();
            SW.SWRowHeaderNoComp(GrdTrial);
        }

        private void BtnCan_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Budget", "Budget Mapping");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CodeGen();
                    GrdTrial.Rows=1;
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
        public void DisplayHeaderTable(String FlagType, String ProgramName)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.InsertExpenseMapping(TxtDeptCode.Text, SWOT_MFG.MdlAuto.StrUserName, MdlAuto.SystemIP, "SelectDetail", TxtExpenseName.Text, ProgramName, TxtAccCode.Text, _intIncNo.ToString());
                if (DS.Rows.Count > 0)
                {
                    TxtDeptCode.Text = Convert.ToString(DS.Rows[0]["DepartmentCode"]);
                    TxtDeptName.Text = Convert.ToString(DS.Rows[0]["DepartmentName"]);
                    txtexpensecode.Text = Convert.ToString(DS.Rows[0]["ExpenseNo"]);
                    TxtExpenseName.Text = Convert.ToString(DS.Rows[0]["ExpenseName"]);
                    TxtAccCode.Text = Convert.ToString(DS.Rows[0]["AccountCode"]);
                    TxtAccName.Text = Convert.ToString(DS.Rows[0]["AccName"]);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTrial_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdTrial.Row;
                if (GrdTrial.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(GrdTrial[selectedRow, 1]) != "")
                        {
                            if (GrdTrial.ColSel == 5)
                            {

                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(GrdTrial[selectedRow, 1]));
                                DisplayHeaderTable("SelectDetail", Convert.ToString(GrdTrial[selectedRow, 1]));
                                SW.SWFormButtonStatus(this, "Update");
                                SW.SetFunctionalrights("Budget", "Budget Mapping");
                            }
                            else if (GrdTrial.ColSel == 6)
                            {
                                StrAction = "Delete";
                                if (SW.ChkReverseData("This Expense", "Tbl_budgetproposaldt", "AccCode", Convert.ToString(GrdTrial[selectedRow, 1]), "", "", "Budget Proposal"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.InsertExpenseMapping(Convert.ToString(GrdTrial[selectedRow, 7]), SWOT_MFG.MdlAuto.StrUserName, MdlAuto.SystemIP, "Delete", TxtExpenseName.Text, Convert.ToString(GrdTrial[selectedRow, 1]), TxtAccCode.Text, _intIncNo.ToString());
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        GrdTrial.Rows = 1;
                                        GrdTrial.Rows = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        SW.SetFunctionalrights("Budget", "Budget Mapping");
                                        FillGrid();
                                    }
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

    }
}
