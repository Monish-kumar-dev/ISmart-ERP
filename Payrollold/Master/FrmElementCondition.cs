using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmElementCondition : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        int IncNo;

        public FrmElementCondition()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }

        private void FrmPayElementMapp_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdPayElementMap);
                SW.SWRowHeaderNo(GrdPayElementMap);
                SW.SWGridColor(GrdSPayElementMap);
                SW.SWRowHeaderNo(GrdSPayElementMap);
                SW.SetFunctionalrights("HR", "Element Condition");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                ChkAttBonus.Checked = true;
                ChkAttBonus.Checked = false;
                //FillGrid();
                TxtElementCode.Focus();
                ComboFill();
                CmpState.SelectedIndex = -1;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_ElementHt", "IncNo", "", "", "", "");
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D4}", IncNo));
            }
        }

        private void FrmPayElementMapp_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPayElementMapp_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("HR", "Element Condition");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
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
            switch (_strOpt)
            {
                
                case "Element":
                    SW.SWComSearch("select distinct ElementCode,Description from Tbl_PayElementMaster", "Element", "ElementCode", "Description", this, "", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Fill":
                    SW.SWComSearch("select Distinct a.EntryNo,a.ElementCode,a.ElementName,a.RevisionNo from Tbl_ElementRev as a,Tbl_PayElementMaster as b where a.ElementCode=b.ElementCode and a.RevisionNo in (Select MAX(RevisionNo) from Tbl_ElementRev where EntryNo=a.EntryNo)", "Fill", "a.ElementCode", "a.ElementName", this, "where", "Element Code", "Element Name", "Asc", "A.RevisionNo", "RevisionNo", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Element":
                    TxtElementCode.Text = FrmView.listvar;
                    TxtElementName.Text = FrmView.ListSubVar;
                    GrdPayElementMap.Focus();
                    break;

                case "Fill":
                    TxtSElementCode.Text = FrmView.listvar;
                    TxtEleCodeEdit.Text = FrmView.ListSubVar;
                    GrdSPayElementMap.Focus();
                    break;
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

        private void InsertTable(String Type)
        { 
                CodeGen();   
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ElementCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("RevisionNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("RevisionDate", typeof(String)));
                DtData.Columns.Add(new DataColumn("ElementName", typeof(String)));
                DtData.Columns.Add(new DataColumn("RangeFrom", typeof(String)));
                DtData.Columns.Add(new DataColumn("RangeTo", typeof(String)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
                DtData.Columns.Add(new DataColumn("Grade", typeof(String)));
                DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtData.Columns.Add(new DataColumn("AttendanceRange", typeof(string)));

                for (int i = 0; i < GrdPayElementMap.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["ElementCode"] = Convert.ToString(TxtElementCode.Text);
                    DRow["RevisionNo"] = Convert.ToString(TxtRevisionNo.Text);
                    DRow["RevisionDate"] = Convert.ToString(TxtRevisionDate.Text);
                    DRow["ElementName"] = TxtElementName.Text;
                    DRow["RangeFrom"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[0].Value);
                    DRow["RangeTo"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[1].Value);
                    DRow["Amount"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[3].Value);
                    DRow["AttendanceRange"] = "";
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdPayElementMap.Rows[i].Cells[2].Value)))
                    {
                        DRow["Grade"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[2].Value).Substring(0, 3);
                    }
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                for (int i = 0; i < GrdAttBonus.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["ElementCode"] = Convert.ToString(TxtElementCode.Text);
                    DRow["RevisionNo"] = Convert.ToString(TxtRevisionNo.Text);
                    DRow["RevisionDate"] = Convert.ToString(TxtRevisionDate.Text);
                    DRow["ElementName"] = TxtElementName.Text;
                    DRow["RangeFrom"] = "0.00";
                    DRow["RangeTo"] = "0.00";
                    DRow["Amount"] = Convert.ToString(GrdAttBonus.Rows[i].Cells[1].Value);
                    DRow["AttendanceRange"] = Convert.ToString(GrdAttBonus.Rows[i].Cells[0].Value);
                    DRow["Grade"] = "";
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                String StrRevionFlag = "";
                if (ChkRevision.Checked == true)
                {
                    StrRevionFlag = "1";

                }
                else
                {
                    StrRevionFlag = "0";
                }
            
             

                dt = BL.ElementCondition(TxtElementCode.Text, TxtElementName.Text, StrRevionFlag, TxtRevisionNo.Text, TxtRevisionDate.Text,
                    SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, CmpState.Text,TxtEntryNo.Text,IncNo,Convert.ToInt16(ChkAttBonus.Checked));

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    GrdPayElementMap.Rows.Clear();
                    SW.SetFunctionalrights("HR", "Element Condition");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    CmbMonth.Enabled = true;
                    ChkRevision.Visible = false;
                    TxtRevisionNo.Visible = false;
                    TxtRevisionDate.Visible = false;
                    LblRevisionNo.Visible = false;
                    TxtElementCode.Focus();
                    if (ChkAttBonus.Checked == true)
                    {
                        ChkAttBonus.Checked = false;
                    }
                    else
                    {
                        ChkAttBonus.Checked = true;
                        ChkAttBonus.Checked = false;
                    }
                    ComboFill();
                    CmpState.Enabled = true;
                    CmpState.SelectedIndex = -1;
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                if (TxtElementCode.Text == "")
                {
                    MessageBox.Show("Element Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtElementCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {

                        if (CmpState.Text != "")
                        {
                            if (BtnSubmit.Text == "&Submit")
                            {
                                bool ChkCon=SW.ChkRepeatDataTwo("Tbl_ElementHt", "ElementCode", TxtElementCode.Text, "State", CmpState.Text);
                                if (ChkCon==false)
                                {
                                    return;
                                }
                            }
                        }
                        if (ChkAttBonus.Checked == false)
                        {
                            if (SW.SWGridValidate(GrdPayElementMap))
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }
                            }
                        }
                        else
                        {
                            if (SW.SWGridValidate(GrdAttBonus))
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                    SW.SetFunctionalrights("HR", "Element Condition");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdPayElementMap.Rows.Clear();
                    StrAction = "Save";
                    CmbMonth.Enabled = true;
                    ChkRevision.Visible = false;
                    TxtRevisionNo.Visible = false;
                    LblRevisionNo.Visible = false;
                    TxtElementCode.Focus();
                    if (ChkAttBonus.Checked == true)
                    {
                        ChkAttBonus.Checked = false;
                    }
                    else
                    {
                        ChkAttBonus.Checked = true;
                        ChkAttBonus.Checked = false;
                    }
            
                    CmpState.Enabled = true;
                    CmpState.SelectedIndex = -1;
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

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    LblHelp.Visible = true;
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

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtElementCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        int MonthNo = CmbMonth.SelectedIndex + 1;
                        if (SW.ChkRepeatData("Tbl_PayElementMapHt", "EmployeeCode", TxtElementCode.Text) == false)
                        {
                            TxtElementCode.Clear();
                            TxtElementName.Clear();
                            TxtElementCode.Focus();
                            MessageBox.Show("Employee Code Already Exists in this Month", CompanyName);
                            return;
                        }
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

        private void TxtEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPayElementMap_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (GrdPayElementMap.CurrentCell.ColumnIndex == 0)
                //{
                //    Callsearch("Element");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
                //    FrmV.ShowDialog(this);
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPayElementMap_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
              
                    if (GrdPayElementMap.RowCount > 1)
                    {
                        LblDeleteRow.Visible = true;
                    }
                    else
                    {
                        LblDeleteRow.Visible = false;
                    }
                    LblInsertRow.Visible = true;
              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPayElementMap_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               
                    LblInsertRow.Visible = false;
                    //if (GrdPayElementMap.CurrentCell.ColumnIndex == 1)
                    //{
                    if (Convert.ToDouble(GrdPayElementMap.CurrentRow.Cells[1].Value) > 0)
                    {
                        double txt1;
                        double txt2;
                        txt1 = Convert.ToDouble(GrdPayElementMap.CurrentRow.Cells[0].Value);
                        txt2 = Convert.ToDouble(GrdPayElementMap.CurrentRow.Cells[1].Value);

                        if (txt1 >= txt2)
                        {
                            GrdPayElementMap.CurrentRow.Cells[1].Value = 0;
                            GrdPayElementMap.CurrentRow.Cells[1].Selected = true;
                            MessageBox.Show("To Range should be greater than From Range", CompanyName);
                        }
                    }
                    //}
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPayElementMap_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               
                    if (GrdPayElementMap.CurrentCell.ColumnIndex == 3)
                    {
                        for (int i = 0; i < GrdPayElementMap.RowCount - 1; i++)
                        {
                            String PERCENTAGE = Convert.ToString(GrdPayElementMap.CurrentRow.Cells[2].Value);
                            Double Per = Convert.ToDouble(GrdPayElementMap.CurrentRow.Cells[3].Value);
                            if (PERCENTAGE == "Percentage" && Per > 100.00)
                            {
                                MessageBox.Show("Percentage should be less than 100", CompanyName);
                                GrdPayElementMap.CurrentRow.Cells[3].Value = 0.00;
                            }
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

        private void GrdPayElementMap_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWGridLastColRowGen(GrdPayElementMap, 0, 13);
                    }
               
                //if (e.KeyCode == Keys.F1)
                //{
                //    if (GrdPayElementMap.CurrentCell.ColumnIndex == 0)
                //    {
                //        Callsearch("Element");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
                //        FrmV.ShowDialog(this);
                //    }
                //}
                 if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdPayElementMap);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdPayElementMap.Rows.Insert(GrdPayElementMap.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdPayElementMap);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPayElementMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
            //    if (GrdPayElementMap.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Element");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
            //        FrmV.ShowDialog(this);
            //    }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPayElementMap_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPayElementMap);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlPayElementMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlPayElementMap.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    ChkRevision.Visible = true;
                    TxtRevisionNo.Visible = false;
                    TxtRevisionDate.Visible = false;
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SWCntrlsClear(this);
                        GrdSPayElementMap.Rows.Clear();
                        ChkRevision.Visible = false;
                        TxtRevisionNo.Visible = false;
                        TxtRevisionDate.Visible = false;
                        LblRevisionNo.Visible = false;
                      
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

        private void TxtYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    e.Handled = true;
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

       
        private void TxtSYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtSYear.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtSYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSYear.Text != "")
                {
                    if (TxtSYear.Text.Length != 4)
                    {
                        MessageBox.Show("Enter Valid Year", CompanyName);
                        TxtSYear.Clear();
                        TxtSYear.Focus();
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

        private void FillGrid()
        {
            //GrdSPayElementMap.Rows.Clear();
            dt = BL.SelectElementCondition("", "", "EditFill");
            if (dt.Rows.Count>0)
            {

                GrdSPayElementMap.AutoGenerateColumns = false;
                GrdSPayElementMap.DataSource = dt;
                SW.SWRowHeaderNo(GrdSPayElementMap);

                //for (int i = 0; i < dt.Rows.Count;i++)
                //{
                //    GrdSPayElementMap.Rows.Add();
                //    GrdSPayElementMap.Rows[i].Cells[0].Value = dt.Rows[i]["EntryNo"].ToString();
                //    GrdSPayElementMap.Rows[i].Cells[1].Value = dt.Rows[i]["ElementCode"].ToString();
                //    GrdSPayElementMap.Rows[i].Cells[2].Value = dt.Rows[i]["ElementName"].ToString();
                //    GrdSPayElementMap.Rows[i].Cells[3].Value = dt.Rows[i]["RevisionNo"].ToString();
                //}
            }
        }


        private void FillGrid1()
        {
            dt = BL.SelectElementCondition("", "", "ShowAll");
            if (dt.Rows.Count > 0)
            {

                GrdSPayElementMap.AutoGenerateColumns = false;
                GrdSPayElementMap.DataSource = dt;
                SW.SWRowHeaderNo(GrdSPayElementMap);

                
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEmployeeCode.Clear();
                TxtSElementCode.Clear();
                CmbSMonth.SelectedIndex = -1;
                TxtSYear.Clear();
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSPayElementMap_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               // if (GrdSPayElementMap.mo)
                if (Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSPayElementMap.CurrentCell.ColumnIndex == 4)
                    {
                       // FrmElementCondition_Activated("", e);
                        SW.SetFunctionalrights("HR", "Element Condition");
                        StrAction = "Update";
                        TxtEntryNo.Text = Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[0].Value);
                        TxtElementCode.Text = Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[1].Value);
                        TxtElementName.Text = Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[2].Value);
                        String RevisionNo = Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[3].Value);

                        DataTable dt = new DataTable();
                        dt = BL.SelectElementCondition(Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[0].Value), "", "SelectHt");

                        SW.SWFormButtonStatus(this, "Update");
                        if (dt.Rows.Count > 0)
                        {
                            ComboFill();
                            CmpState.Text = dt.Rows[0]["State"].ToString();
                            ChkAttBonus.Checked = Convert.ToBoolean(dt.Rows[0]["AttendancesBonus"]);
                          //  CmpState.Enabled = false;
                         }
                        if (ChkAttBonus.Checked == false)
                        {
                            GrdAttBonus.Rows.Clear();
                            DisplayDtTable(TxtEntryNo.Text, RevisionNo, "SelectDt");
                        }
                        else
                        {
                            DataTable SelectDtData = new DataTable();
                            SelectDtData = BL.SelectElementCondition(TxtEntryNo.Text, RevisionNo, "SelectDt");
                            if (SelectDtData.Rows.Count > 0)
                            {
                                GrdPayElementMap.Rows.Clear();
                                GrdAttBonus.Rows.Clear();
                                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                                {
                                    GrdAttBonus.Rows.Add();
                                    GrdAttBonus.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["AttendanceRange"].ToString();
                                    GrdAttBonus.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["Amount"].ToString();
                                }
                            }
                        }

                        TbCtrlPayElementMap.SelectedTab = Add;
                        GrdPayElementMap.Focus();

                        CmbMonth.Enabled = false;
                    }
                    else if (GrdSPayElementMap.CurrentCell.ColumnIndex == 5)
                    {
                        //FrmElementCondition_Activated("", e);
                        SW.SetFunctionalrights("HR", "Element Condition");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectElementCondition(Convert.ToString((GrdSPayElementMap.CurrentRow.Cells[0].Value)),"","Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
                            ComboFill();
                            CmpState.Enabled = true;
                            CmpState.SelectedIndex = -1;
                        }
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

        private void GrdSPayElementMap_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSPayElementMap);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSPayElementMap_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSPayElementMap);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String ElementCode, String RevisionNo, String Type)
        {
            try
            {
                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.SelectElementCondition(TxtEntryNo.Text, RevisionNo, Type);
                if (SelectDtData.Rows.Count > 0)
                {
             
                        GrdPayElementMap.Columns[0].Visible = true;
                        GrdPayElementMap.Columns[1].Visible = true;
                        GrdPayElementMap.Columns[2].Visible = false;
                   

                    GrdPayElementMap.Rows.Clear();
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GrdPayElementMap.Rows.Add();
                        GrdPayElementMap.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["RangeFrom"].ToString();
                        GrdPayElementMap.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["RangeTo"].ToString();
                      
                        GrdPayElementMap.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Amount"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkRevision_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (ChkRevision.Checked == true)
                    {
                        LblRevisionNo.Visible = true;
                        TxtRevisionNo.Visible = true;
                        TxtRevisionDate.Visible = true;

                        int count = 0;
                        dt = BL.SelectElementCondition(TxtEntryNo.Text, "", "ChkRev");
                        //SqlCommand cmd = new SqlCommand("Select Max(RevisionNo) as 'RevisionNo' From Tbl_ElementRev Where ElementCode='" + TxtElementCode.Text + "'", con);
                       if(dt.Rows.Count>0)
                        {
                            if (dt.Rows[0]["RevisionNo"] == DBNull.Value)
                            {
                                count = 1;
                            }
                            else
                            {
                                count = Convert.ToInt32(dt.Rows[0]["RevisionNo"].ToString());
                                count += 1;
                            }
                        }
                        TxtRevisionNo.Text = count.ToString();
                        TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    }

                    else
                    {
                        LblRevisionNo.Visible = false;
                        TxtRevisionNo.Visible = false;
                        TxtRevisionDate.Visible = false;
                        TxtRevisionNo.Clear();
                        TxtRevisionDate.Clear();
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

     
        private void ChkResign_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSEmployeeCode.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtElementCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    Callsearch("Element");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElementCondition");
                    FrmV.ShowDialog(this);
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

        private void TxtElementCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Element");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElementCondition");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtElementCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Element");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElementCondition");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmElementCondition_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Element Condition", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Element Condition", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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

        private void TxtSElementCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSElementCode.Text != "")
                {
                    dt = BL.SelectElementCondition(TxtSElementCode.Text, "", "TextChanged");
                    //GrdSPayElementMap.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {

                        GrdSPayElementMap.AutoGenerateColumns = false;
                        GrdSPayElementMap.DataSource = dt;
                        SW.SWRowHeaderNo(GrdSPayElementMap);

                        //for (int i = 0; i < dt.Rows.Count; i++)
                        //{
                        //    GrdSPayElementMap.Rows.Add();
                        //    GrdSPayElementMap.Rows[i].Cells[0].Value = dt.Rows[i]["EntryNo"].ToString();
                        //    GrdSPayElementMap.Rows[i].Cells[1].Value = dt.Rows[i]["ElementCode"].ToString();
                        //    GrdSPayElementMap.Rows[i].Cells[2].Value = dt.Rows[i]["ElementName"].ToString();
                        //    GrdSPayElementMap.Rows[i].Cells[3].Value = dt.Rows[i]["RevisionNo"].ToString();
                        //}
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
        private void TxtSElementCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Fill");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElementCondition");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSElementCode_Enter(object sender, EventArgs e)
        {

            try
            {
                LblSHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSElementCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Fill");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElementCondition");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSElementCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Fill");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ElementCondition");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSElementCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkGrade_CheckedChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                GrdPayElementMap.Rows.Clear();
               
                    GrdPayElementMap.Columns[0].Visible = true;
                    GrdPayElementMap.Columns[1].Visible = true;
                    GrdPayElementMap.Columns[2].Visible = false;
                
            }
       
        
        
}

        private void ComboFill()
        {
            try
            {
           
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmpState_Enter(object sender, EventArgs e)
        {
           

        }

        private void CmpState_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
            if (e.KeyChar == (char)Keys.Delete)
            {
                e.Handled = true;
            }
        }

        private void CmpState_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmpState.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    bool ChkCon = SW.ChkRepeatDataTwo("Tbl_ElementHt", "ElementCode", TxtElementCode.Text, "State", CmpState.Text);
                    if (ChkCon == false)
                    {
                        CmpState.Text = "";
                    }
                }
            }   
        }

        private void ChkAttBonus_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkAttBonus.Checked == true)
            {
                GrdAttBonus.Rows.Clear();
                GrdPayElementMap.Rows.Clear();
                GrdAttBonus.Visible = true;
                GrdPayElementMap.Visible = false;
            }
            else
            {
                GrdAttBonus.Rows.Clear();
                GrdPayElementMap.Rows.Clear();
                GrdAttBonus.Visible = false;
                GrdPayElementMap.Visible = true;
            }
        }






    }




}
