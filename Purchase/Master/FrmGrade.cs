using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;


namespace SWOT_MFG
{
    public partial class FrmGrade : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, TmpInc;

        DataTable dt = new DataTable();

        public FrmGrade()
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

        private void AutoGradeCode()
        {
            if (StrAction == "Save" || StrAction == "Update")
            {

                string TmpStr;
                DataTable Dt1 = new DataTable();
                Dt1 = BL.DeleteGradeMaster("", "MaxDpCode");
                if (Dt1.Rows.Count > 0)
                {
                    TmpStr = Dt1.Rows[0]["INCNO"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String GradeCode = "GR" + TmpInc;
                        TxtGradeCode.Text = GradeCode.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String GradeCode = "GR" + TmpInc.ToString();
                        TxtGradeCode.Text = GradeCode.ToString();
                    }
                }
            }
        }

        private void FrmGrade_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdGrade);
                SW.SWRowHeaderNo(GrdGrade);
                SW.SetFunctionalrights("Purchase", "Grade Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.DeleteDepartmentMaster("", "GradeAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtGradeCode, DtSelect);
                //*****//
                FillGrid();
                AutoGradeCode();
                TxtStandardCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDepartment_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmGrade_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Purchase", "Grade Master");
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
                case "StandardMaster":
                    SW.SWComSearch("select distinct StandardCode,StandardName from Tbl_StandardMaster", "StandardMaster", "StandardCode", "StandardName", this, "", "Standard Code", "Standard Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "GradeMaster":
                    SW.SWComSearch("select distinct GradeCode,GradeName,StandardCode from Tbl_GradeMaster", "GradeMaster", "GradeName", "GradeCode", this, "", "Grade Code", "Grade Name", "Asc", "StandardCode", "Standard Code", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "GradeMaster":
                    TxtSGradeCode.Text = FrmView.listvar;
                    break;
                case "StandardMaster":
                    TxtStandardCode.Text = FrmView.listvar;
                    TxtStandardName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertGrade(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertGrade(StrFlagtype);
            }
        }

        private void InsertGrade(String Type)
        {
            if (Type == "Insert")
            {
                AutoGradeCode();
            }
            dt.Rows.Clear();

            dt = BL.GradeMaster(TxtStandardCode.Text, TxtGradeCode.Text, TxtGradeName.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, TmpInc);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Grade Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.DeleteGradeMaster("", "GradeAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtGradeCode, DtSelect);
                //*****//
                FillGrid();
                AutoGradeCode();
                TxtStandardCode.Focus();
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
                if (TxtStandardCode.Text == "")
                {
                    MessageBox.Show("Standard Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtStandardCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.ChkReverseData("This GradeCode", "Tbl_ItemHd", "Grade",TxtGradeCode.Text, "", "", "Item Details"))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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
                    SW.SetFunctionalrights("Purchase", "Grade Master");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    AutoGradeCode();
                    TxtStandardCode.Focus();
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

        //private void TxtStandardCode_KeyDown(object sender, KeyEventArgs e)
        //{
        //    try
        //    {
        //        if (StrAction == "Update")
        //        {
        //            if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
        //            {
        //                e.Handled = false;
        //            }
        //            else
        //            {
        //                e.Handled = true;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtStandardCode_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        if (StrAction == "Update")
        //        {
        //            e.Handled = true;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtStandardCode_Validated(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtStandardCode.Text != "")
        //        {
        //            if (StrAction == "Save")
        //            {
        //                if (SW.ChkRepeatData("Tbl_DepartmentMaster", "DepartmentCode", TxtStandardCode.Text) == false)
        //                {
        //                    TxtStandardCode.Text = "";
        //                    TxtStandardCode.Focus();
        //                }
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtDepartmentName_Validated(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (TxtGradeCode.Text != "")
        //        {
        //            if (StrAction == "Save")
        //            {
        //                if (SW.ChkRepeatData("Tbl_DepartmentMaster", "DepartmentName", TxtGradeCode.Text) == false)
        //                {
        //                    TxtGradeCode.Text = "";
        //                    TxtGradeCode.Focus();
        //                }
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void TxtSGradeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GradeMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Grade");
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

        private void TxtSGradeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSGradeCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGradeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GradeMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Grade");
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

        private void TxtSGradeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GradeMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Grade");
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

        private void TxtSGradeCode_Leave(object sender, EventArgs e)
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

        private void TxtSGradeCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSGradeCode.Text != "")
                {
                    GrdGrade.Rows.Clear();
                    DataTable SelectDtData = new DataTable();
                    SelectDtData = BL.DeleteGradeMaster(TxtSGradeCode.Text, "Select");
                    if (SelectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < SelectDtData.Rows.Count; i++)
                        {
                            GrdGrade.Rows.Add();
                            GrdGrade.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["StandardCode"].ToString();
                            GrdGrade.Rows[i].Cells[1].Value = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", SelectDtData.Rows[i]["StandardCode"].ToString());
                            GrdGrade.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["GradeCode"].ToString();
                            GrdGrade.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["GradeName"].ToString();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSGradeCode.Clear();
                GrdGrade.Rows.Clear();
                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.DeleteGradeMaster("", "ShowAll");

                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GrdGrade.Rows.Add();
                        GrdGrade.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["StandardCode"].ToString();
                        GrdGrade.Rows[i].Cells[1].Value = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", SelectDtData.Rows[i]["StandardCode"].ToString());
                        GrdGrade.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["GradeCode"].ToString();
                        GrdGrade.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["GradeName"].ToString();
                    }
                }
                SW.SWRowHeaderNo(GrdGrade);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeprtment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdGrade.CurrentRow.Cells[2].Value) != "")
                {
                    if (GrdGrade.CurrentCell.ColumnIndex == 4)
                    {
                      //  FrmDepartment_Activated("", e);
                        SW.SetFunctionalrights("Purchase", "Grade Master");
                        StrAction = "Update";
                        DataTable DtEdit = new DataTable();
                        DtEdit = BL.DeleteGradeMaster(Convert.ToString(GrdGrade.CurrentRow.Cells[2].Value), "Select");
                        if (DtEdit.Rows.Count > 0)
                        {
                            TxtGradeCode.Text = DtEdit.Rows[0]["GradeCode"].ToString();
                            TxtGradeName.Text = DtEdit.Rows[0]["GradeName"].ToString();
                            TxtStandardCode.Text = DtEdit.Rows[0]["StandardCode"].ToString();
                            TxtStandardName.Text = DtEdit.Rows[0]["StandardName"].ToString();
                        }
                           
                        TmpInc = SW.SWGet_Name("IncNo", "Tbl_GradeMaster", "GradeCode", TxtGradeCode.Text);
                        TxtGradeName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdGrade.CurrentCell.ColumnIndex == 5)
                    {
                       // FrmDepartment_Activated("", e);
                        SW.SetFunctionalrights("Purchase", "Grade Master");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This GradeCode", "Tbl_ItemHd", "Grade", Convert.ToString(GrdGrade.CurrentRow.Cells[1].Value), "", "", "Item Details"))
                        {
                           //if (SW.ChkReverseData("This GradeCode", "Tbl_GradeMaster", "GradeCode", Convert.ToString(GrdGrade.CurrentRow.Cells[1].Value), "", "", "Employee Master"))
                           // {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteGradeMaster(Convert.ToString(GrdGrade.CurrentRow.Cells[2].Value), "Delete");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                        //***Auto Complete
                                        DataTable DtSelect = new DataTable();
                                        DtSelect = BL.DeleteGradeMaster("", "GradeAutoComplete");
                                        SW.SWSetAutoCompleteTextBox(TxtGradeCode, DtSelect);
                                        //*****//
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    SW.SWCntrlsClear(this);
                                    SW.SWFormButtonStatus(this, "Save");
                                    AutoGradeCode();
                                    FillGrid();
                                }
                                }
                        }
                    //}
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

        private void GrdGrade_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdGrade);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGrade_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdGrade);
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
            GrdGrade.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.DeleteGradeMaster("", "EditFill");

            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdGrade.Rows.Add();
                    GrdGrade.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["StandardCode"].ToString();
                    GrdGrade.Rows[i].Cells[1].Value = SW.SWGet_Name("StandardName","Tbl_StandardMaster","StandardCode",SelectDtData.Rows[i]["StandardCode"].ToString());
                    GrdGrade.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["GradeCode"].ToString();
                    GrdGrade.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["GradeName"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdGrade);
        }

        private void TxtStandardCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("StandardMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Grade");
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

        private void TxtStandardCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtStandardName, label2, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStandardCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("StandardMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Grade");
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

        private void TxtStandardCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("StandardMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Grade");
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

        private void TxtStandardCode_Leave(object sender, EventArgs e)
        {
            try
            {
                label2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGradeName_Validated(object sender, EventArgs e)
        {
            if (TxtGradeName.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatDataTwo("Tbl_GradeMaster", "StandardCode", TxtStandardCode.Text, "GradeName", TxtGradeName.Text) == false)
                    {
                        TxtGradeName.Text = "";
                        TxtGradeName.Focus();
                    }
                }
            }
        }

        private void GrdGrade_RowsAdded_1(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGrade);
        }

        private void GrdGrade_RowsRemoved_1(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGrade);
        }

        //private void GrdGrade_Activated(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        String Temp = "";
        //        Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Department", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
        //        if (Temp == "")
        //        {
        //            MdlAuto.StrUpate = "0";
        //        }
        //        else
        //        {
        //            MdlAuto.StrUpate = "1";
        //        }
        //        String Temp1 = "";
        //        Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Department", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
        //        if (Temp1 == "")
        //        {
        //            MdlAuto.StrDelete = "0";
        //        }
        //        else
        //        {
        //            MdlAuto.StrDelete = "1";
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

    }
}
