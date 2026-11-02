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
    public partial class FrmContractWorker : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;
        
        DataTable dt = new DataTable();
        
        public FrmContractWorker()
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
                Dt1 = BL.SelectVendorContarct("", "MaxEmpType");
                if (Dt1.Rows.Count > 0)
                {
                    TmpStr = Dt1.Rows[0]["INCNO"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "1";
                        String VenCode = TmpInc;
                        TxtCtNo.Text = VenCode.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(Convert.ToInt64(TmpStr) + 1);
                        String VenCode = TmpInc.ToString();
                        TxtCtNo.Text = VenCode.ToString();
                    }
                }             
            }
        }       

        private void FrmEmployeeType_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdEmpType);
                SW.SWRowHeaderNo(GrdEmpType);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                AutoGradeCode();
                TxtCtNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmEmployeeType_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmEmployeeType_FormClosing(object sender, FormClosingEventArgs e)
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
                case "Vendor":
                    SW.SWComSearch("select distinct ContractCode, VendorCode,VendorName from Tbl_ContractWorker", "Vendor", "ContractCode", "VendorCode", this, "", "Contract Code", "Vendor Code", "Asc", "VendorName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                //case "VendorCodes":
                //    SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd ", "VendorCodes", "PartyCode", "PartyName", this, "", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Vendor":
                    TxtSVendorCode.Text = FrmView.listvar;
                    break;

                //case "VendorCodes":
                //    TxtVendorCode.Text = FrmView.listvar;
                //    TxtVendorName.Text = FrmView.ListSubVar;
                //    break;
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

            dt = BL.VendorContract(TxtCtNo.Text,TxtVendorCode.Text ,TxtVendorName.Text,TmpInc, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                AutoGradeCode();
                TxtCtNo.Focus();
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
                if (TxtCtNo.Text == "")
                {
                    MessageBox.Show("Vendor Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCtNo.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    AutoGradeCode();
                    TxtCtNo.Focus();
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

        private void TxtEmployeeTypeCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtEmployeeTypeCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtEmployeeTypeCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCtNo.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_ContractWorker", "VendorCode", TxtCtNo.Text) == false)
                        {
                            TxtCtNo.Text = "";
                            TxtCtNo.Focus();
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

        private void TxtEmployeeTypeName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtVendorName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_ContractWorker", "VendorName", TxtVendorName.Text) == false)
                        {
                            TxtVendorName.Text = "";
                            TxtVendorName.Focus();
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

        private void TxtSEmployeeTypeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Vendor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractWorker");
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

        private void TxtSEmployeeTypeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSVendorCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeTypeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Vendor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractWorker");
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

        private void TxtSEmployeeTypeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractWorker");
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

        private void TxtSEmployeeTypeCode_Leave(object sender, EventArgs e)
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

        private void TxtSEmployeeTypeCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSVendorCode.Text != "")
                {
                    //GrdEmpType.Rows.Clear();
                    DataTable SelectDtData = new DataTable();
                    SelectDtData = BL.SelectVendorContarct(TxtSVendorCode.Text, "Select");
                    if (SelectDtData.Rows.Count > 0)
                    {
                        GrdEmpType.AutoGenerateColumns = false;
                        GrdEmpType.DataSource = SelectDtData;
                        SW.SWRowHeaderNo(GrdEmpType);
                        //for (int i = 0; i < SelectDtData.Rows.Count; i++)
                        //{
                        //    GrdEmpType.Rows.Add();
                        //    GrdEmpType.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["ContractCode"].ToString();
                        //    GrdEmpType.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["VendorCode"].ToString();
                        //    GrdEmpType.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["VendorName"].ToString();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSVendorCode.Clear();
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

        private void GrdGrade_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEmpType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdEmpType.CurrentCell.ColumnIndex == 3)
                    {
                        FrmEmployeeType_Activated("", e);
                        StrAction = "Update";
                        TxtCtNo.Text = Convert.ToString(GrdEmpType.CurrentRow.Cells[0].Value);
                        TxtVendorCode.Text = Convert.ToString(GrdEmpType.CurrentRow.Cells[1].Value);
                        TxtVendorName.Text = Convert.ToString(GrdEmpType.CurrentRow.Cells[2].Value);
                        TmpInc = SW.SWGet_Name("IncNo", "Tbl_ContractWorker", "VendorCode", TxtCtNo.Text);
                        TxtVendorName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdEmpType.CurrentCell.ColumnIndex == 4)
                    {
                        FrmEmployeeType_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Contract Code", "Tbl_EmployeeMaster", "ContractCode", Convert.ToString(GrdEmpType.CurrentRow.Cells[0].Value), "", "", "Attendance"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectVendorContarct(Convert.ToString(GrdEmpType.CurrentRow.Cells[0].Value), "Delete");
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
                                SW.SWCntrlsClear(this);
                                SW.SWFormButtonStatus(this, "Save");
                                AutoGradeCode();
                                FillGrid();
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

        private void GrdDeprtment_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEmpType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDeprtment_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEmpType);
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
            //GrdEmpType.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectVendorContarct("", "EditFill");
            if (SelectDtData.Rows.Count > 0)
            {
                GrdEmpType.AutoGenerateColumns = false;
                GrdEmpType.DataSource = SelectDtData;
                SW.SWRowHeaderNo(GrdEmpType);

                //for (int i = 0; i < SelectDtData.Rows.Count; i++)
                //{
                //    GrdEmpType.Rows.Add();
                //    GrdEmpType.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["ContractCode"].ToString();
                //    GrdEmpType.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["VendorCode"].ToString();
                //    GrdEmpType.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["VendorName"].ToString();
                //}
            }
            else
            {
                GrdEmpType.DataSource = SelectDtData;
                GrdEmpType.Refresh();
            }
        }

        private void FillGrid1()
        {
            //GrdEmpType.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectVendorContarct("", "ShowAll");
            if (SelectDtData.Rows.Count > 0)
            {
                GrdEmpType.AutoGenerateColumns = false;
                GrdEmpType.DataSource = SelectDtData;
                SW.SWRowHeaderNo(GrdEmpType);
 
            }
            else
            {
                GrdEmpType.DataSource = SelectDtData;
                GrdEmpType.Refresh();
            }
        }

        private void FrmEmployeeType_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
              //  Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Employee Type", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
               // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Employee Type", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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

        private void TxtVendorCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("VendorCodes");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractWorker");
            //    FrmV.ShowDialog(this);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtVendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("VendorCodes");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractWorker");
            //            FrmV.ShowDialog(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //            e.Handled = true;
            //        }
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtVendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("VendorCodes");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ContractWorker");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
    }
}
