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
    public partial class FrmPayElement : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        
        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmPayElement()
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

      

        private void FrmPayElement_KeyPress(object sender, KeyPressEventArgs e)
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
                //SW.EscapeEvent(this, e);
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
                case "PayListMaster":
                    if (CmbSCategory.Text != "")
                    {
                        SW.SWComSearch("SELECT ElementCode,Description FROM Tbl_PayElementMaster Where Category ='" + CmbSCategory.Text + "'", "PayListMaster", "ElementCode", "Description", this, "where", "Element Code", "Description", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        SW.SWComSearch("SELECT ElementCode,Description FROM Tbl_PayElementMaster", "PayListMaster", "ElementCode", "Description", this, "", "Element Code", "Description", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
                case "Department":
                    SW.SWComSearch("select distinct DepartmentCode from Tbl_DesignationMaster", "DesignationMaster", "DesignationCode", "DesignationName", this, "", "Designation Code", "Designation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "PayListMaster":
                    TxtSElementCode.Text = FrmView.listvar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertDesignation(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertDesignation(StrFlagtype);
            }
        }

        private void InsertDesignation(String Type)
        {
            dt.Rows.Clear();

            dt = BL.PayElementMaster(CmbCategory.Text, TxtElementCode.Text, TxtDescription.Text, cmbED.Text, TxtShortName.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, CmbAffIN.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                cmbED.SelectedIndex = -1;
                CmbCategory.SelectedIndex =- 1;
                SW.SetFunctionalrights("HR", "Pay Element");
                StrAction = "Save";
                CmbAffIN.SelectedIndex = -1;
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.DeletePayElementMaster("", "DescriptionAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtDescription, DtSelect);
                //*****//
                FillGrid();
                CmbCategory.Focus();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Pay Element");
                    CmbCategory.Enabled = true;
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    cmbED.SelectedIndex = -1; ;
                    CmbCategory.SelectedIndex = -1;
                    StrAction = "Save";
                    CmbAffIN.SelectedIndex = -1;
                    FillGrid();
                    CmbCategory.Focus();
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
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                    {
                        e.Handled = false;
                    }
                    else
                    {
                        e.Handled = true;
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

        private void TxtElementCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    e.Handled = true;
                }
                else
                {
                    if ((e.KeyChar != (char)Keys.Space))
                    {
                        (e.KeyChar) = Char.ToUpper(e.KeyChar);
                        SW.SpaceValidate(TxtElementCode, e);
                        SW.charValidate(TxtElementCode, e);
                    }
                    else
                    {
                        e.Handled = true;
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

        private void TxtElementCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtElementCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_PayElementMaster", "ElementCode", TxtElementCode.Text) == false)
                        {
                            TxtElementCode.Text = "";
                            TxtElementCode.Focus();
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

        private void TxtDesignationName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDescription.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_DesignationMaster", "DesignationName", TxtDescription.Text) == false)
                        {
                            TxtDescription.Text = "";
                            TxtDescription.Focus();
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

        private void TxtSElementCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PayListMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMaster");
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
                SW.VisibleF1Hlp(TxtSElementCode, LblHelp, 0);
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
                        Callsearch("PayListMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMaster");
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
                    Callsearch("PayListMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMaster");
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

        private void TxtSElementCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                
                if (TxtSElementCode.Text != "")
                {
                   // GrdPayElement.Rows.Clear();
                    DataTable Dt1 = new DataTable();
                    Dt1 = BL.DeletePayElementMaster(TxtSElementCode.Text, "Select");
                    if (Dt1.Rows.Count > 0)
                    {
                        //for (int i = 0; i < Dt1.Rows.Count; i++)
                        //{
                        //    GrdPayElement.Rows.Add();
                        //    GrdPayElement.Rows[i].Cells[0].Value = Dt1.Rows[i]["Category"].ToString();
                        //    GrdPayElement.Rows[i].Cells[1].Value = Dt1.Rows[i]["ElementCode"].ToString();
                        //    GrdPayElement.Rows[i].Cells[2].Value = Dt1.Rows[i]["Description"].ToString();
                        //    GrdPayElement.Rows[i].Cells[3].Value = Dt1.Rows[i]["ED"].ToString();
                        //    GrdPayElement.Rows[i].Cells[4].Value = Dt1.Rows[i]["ShortName"].ToString();
                        //}
                        GrdPayElement.AutoGenerateColumns = false;
                        GrdPayElement.DataSource = Dt1;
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
                TxtSElementCode.Clear();
                CmbSCategory.SelectedIndex = -1; ;
                GrdPayElement.AutoGenerateColumns = false;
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

        private void FillGrid()
        {
            //GrdPayElement.Rows.Clear();
            DataTable Dt1 = new DataTable();
            Dt1 = BL.DeletePayElementMaster("", "EditFill");
            if (Dt1.Rows.Count > 0)
            {
                //for (int i = 0; i < Dt1.Rows.Count; i++)
                //{
                //    GrdPayElement.Rows.Add();
                //    GrdPayElement.Rows[i].Cells[0].Value = Dt1.Rows[i]["Category"].ToString();
                //    GrdPayElement.Rows[i].Cells[1].Value = Dt1.Rows[i]["ElementCode"].ToString();
                //    GrdPayElement.Rows[i].Cells[2].Value = Dt1.Rows[i]["Description"].ToString();
                //    GrdPayElement.Rows[i].Cells[3].Value = Dt1.Rows[i]["ED"].ToString();
                //    GrdPayElement.Rows[i].Cells[4].Value = Dt1.Rows[i]["ShortName"].ToString();
                //}
                GrdPayElement.AutoGenerateColumns = false;
                GrdPayElement.DataSource = Dt1;
            }
        }
        private void FillGrid1()
        {
           
            DataTable Dt1 = new DataTable();
            Dt1 = BL.DeletePayElementMaster("", "EditFill1");
            if (Dt1.Rows.Count > 0)
            {
                GrdPayElement.AutoGenerateColumns = false;
                GrdPayElement.DataSource = Dt1;
            }
        }

        private void GrdPayElement_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdPayElement.CurrentRow.Cells[1].Value) != "")
                {
                    if (GrdPayElement.CurrentCell.ColumnIndex == 5)
                    {
                        FrmPayElement_Activated("", e);
                        SW.SetFunctionalrights("HR", "Pay Element");
                        StrAction = "Update";
                        CmbCategory.Enabled = false;
                        CmbCategory.Text = Convert.ToString(GrdPayElement.CurrentRow.Cells[0].Value);
                        TxtElementCode.Text = Convert.ToString(GrdPayElement.CurrentRow.Cells[1].Value);
                        TxtDescription.Text = Convert.ToString(GrdPayElement.CurrentRow.Cells[2].Value);
                        cmbED.Text = Convert.ToString(GrdPayElement.CurrentRow.Cells[3].Value);
                        TxtShortName.Text = Convert.ToString(GrdPayElement.CurrentRow.Cells[4].Value);
                        CmbAffIN.Text = SW.SWGet_Name("AffectedIN", "Tbl_PayElementMaster", "ElementCode", TxtElementCode.Text);
                        TxtDescription.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }

                    else if (GrdPayElement.CurrentCell.ColumnIndex == 6)
                    {
                        FrmPayElement_Activated("", e);
                        SW.SetFunctionalrights("HR", "Pay Element");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This PayElement", "Tbl_PaySlipOrder", "PayElement", Convert.ToString(GrdPayElement.CurrentRow.Cells[1].Value), "", "", "Pay Slip Order"))
                        {
                            if (SW.ChkReverseData("This PayElement", "Tbl_ElementCalcFixHd", "ElementCode", Convert.ToString(GrdPayElement.CurrentRow.Cells[1].Value), "", "", "Element Calculation Procedure"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    SW.SWCntrlsClear(this);
                                    cmbED.SelectedIndex = -1;
                                    SW.SWFormButtonStatus(this, "Save");
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeletePayElementMaster(Convert.ToString(GrdPayElement.CurrentRow.Cells[1].Value), "Delete");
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
                                        DtSelect = BL.DeletePayElementMaster("", "DescriptionAutoComplete");
                                        SW.SWSetAutoCompleteTextBox(TxtDescription, DtSelect);
                                        //*****//
                                        SW.SWCntrlsClear(this);
                                        
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    FillGrid();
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

        private void CmbSCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSElementCode.Clear();
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Select Category,ElementCode,Description,ED,ShortName From Tbl_PayElementMaster Where Category='" + CmbSCategory.Text + "'", con);
                TheReader = cmd.ExecuteReader();
                int row = 0;
                if (TheReader.HasRows)
                {
                    GrdPayElement.Rows.Clear();
                    while (TheReader.Read())
                    {
                        GrdPayElement.Rows.Add();
                        GrdPayElement.Rows[row].Cells[0].Value = TheReader["Category"].ToString();
                        GrdPayElement.Rows[row].Cells[1].Value = TheReader["ElementCode"].ToString();
                        GrdPayElement.Rows[row].Cells[2].Value = TheReader["Description"].ToString();
                        GrdPayElement.Rows[row].Cells[3].Value = TheReader["ED"].ToString();
                        GrdPayElement.Rows[row].Cells[4].Value = TheReader["ShortName"].ToString();
                        row += 1;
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

        private void CmbSCategory_Enter(object sender, EventArgs e)
        {
            try
            {
                con = SW.SwotConnection();
                con.Open();
                CmbSCategory.Items.Clear();
                cmd = new SqlCommand("select distinct Category from Tbl_PayElementMaster", con);
                TheReader = cmd.ExecuteReader();
                CmbSCategory.Items.Clear();
                while (TheReader.Read())
                {
                     CmbSCategory.Items.Add(TheReader["Category"].ToString());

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

        private void FrmPayElement_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdPayElement);
                SW.SWRowHeaderNo(GrdPayElement);
                SW.SetFunctionalrights("HR", "Pay Element");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.DeletePayElementMaster("", "DescriptionAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtDescription, DtSelect);
                //*****//
                FillGrid();
                CmbCategory.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FrmPayElement_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Pay Element");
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

        private void GrdPayElement_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPayElement);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPayElement_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPayElement);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbCategory_Validated(object sender, EventArgs e)
        {
            try
            {
                if (CmbCategory.Text != "" && CmbCategory.Text != "OTHERS")
                {
                    if (StrAction == "Save")
                    {
                        //if (SW.ChkRepeatData("Tbl_PayElementMaster", "Category", CmbCategory.Text) == false)
                        //{
                        //    CmbCategory.SelectedIndex=-1;
                        //    CmbCategory.Focus();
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

        private void FrmPayElement_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Pay Element", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Pay Element", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
    }
}
