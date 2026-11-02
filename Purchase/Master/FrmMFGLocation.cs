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
    public partial class FrmMFGLocation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        
        DataTable dt = new DataTable();

       
        
       

        public FrmMFGLocation()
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

      
        private void FrmDepartment_Load(object sender, EventArgs e)
        {
            
        }

        public void DisplayHeaderTable(String MfgType,String FlagType,string code)
        {
            try
            {
                //String LocationCode;
                DataTable DT = new DataTable();
                DT = BL.SelectMFGLocation(MfgType, "Select",code);
                if (DT.Rows.Count > 0)
                {

                    CmbType.Text = DT.Rows[0]["MfgType"].ToString();
                    TxtPrefix.Text = DT.Rows[0]["MfgPrefix"].ToString();
                    TxtCode.Text = DT.Rows[0]["MfgCode"].ToString();
                    TxtName.Text = DT.Rows[0]["MfgName"].ToString();
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDepartment_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void FrmDepartment_FormClosing(object sender, FormClosingEventArgs e)
        {
           
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
              
                case "Location":

                    if (CmbType.Text == "Location")
                    {
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location where LocationCode not in(select distinct MfgCode  From Tbl_MfgLocation where MfgType='Location')", "Location", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    }
                    else 
                    {
                        SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd where Partycode not in(select distinct MfgCode  From Tbl_MfgLocation where MfgType='Vendor')", "Location", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                

                case "Location":
                    TxtCode.Text = FrmView.listvar;
                    TxtName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertDepartment(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertDepartment(StrFlagtype);
            }
        }

        private void InsertDepartment(String FlagType)
        {
            if (FlagType == "Insert")
            {
               // AutoDepartmentCode();
            }
            dt.Rows.Clear();

            dt = BL.MFGLocation(CmbType.Text, TxtCode.Text, TxtName.Text, TxtPrefix.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
              
                FillGrid();
                CmbType.Focus();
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
                if (CmbType.Text == "")
                {
                    MessageBox.Show("MFG Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmbType.Focus();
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
                    CmbType.Focus();
                    CmbType.Enabled = true;
                    TxtCode.Enabled = true;
                    TxtName.Enabled = true;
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

        private void TxtDepartmentCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtDepartmentCode_KeyPress(object sender, KeyPressEventArgs e)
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

      

        private void TxtDepartmentName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPrefix.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_DepartmentMaster", "DepartmentName", TxtPrefix.Text) == false)
                        {
                            TxtPrefix.Text = "";
                            TxtPrefix.Focus();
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

        private void TxtSDepartmentCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DepartmentMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepartmentMaster");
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

        private void TxtSDepartmentCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSType, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDepartmentCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DepartmentMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepartmentMaster");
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

        private void TxtSDepartmentCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DepartmentMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepartmentMaster");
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

        private void TxtSDepartmentCode_Leave(object sender, EventArgs e)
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

        private void TxtSDepartmentCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSType.Text != "")
                {
                    GrdDeprtment.Rows.Clear();
                    DataTable SelectDtData = new DataTable();
                    SelectDtData = BL.SelectMFGLocation(TxtSType.Text, "Select","");
                    if (SelectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < SelectDtData.Rows.Count; i++)
                        {
                            GrdDeprtment.Rows.Add();
                            GrdDeprtment.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["MfgType"].ToString();
                            GrdDeprtment.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["MfgPrefix"].ToString();
                            GrdDeprtment.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["MfgCode"].ToString();
                            GrdDeprtment.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["MfgName"].ToString();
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
                TxtSType.Clear();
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

        private void GrdDeprtment_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdDeprtment.CurrentCell.ColumnIndex == 4)
                    {
                        FrmMFGLocation_Activated("", e);
                        StrAction = "Update";
                        CmbType.Text = Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value);
                        TxtPrefix.Text = Convert.ToString(GrdDeprtment.CurrentRow.Cells[1].Value);
                        TxtCode.Text = Convert.ToString(GrdDeprtment.CurrentRow.Cells[2].Value);
                        DisplayHeaderTable(Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value), "Select",Convert.ToString(GrdDeprtment.CurrentRow.Cells[2].Value));
                        TxtPrefix.Focus();
                        CmbType.Enabled = false;
                        TxtCode.Enabled = false;
                        TxtName.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdDeprtment.CurrentCell.ColumnIndex == 5)
                    {
                        FrmMFGLocation_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectMFGLocation(Convert.ToString(GrdDeprtment.CurrentRow.Cells[0].Value), "Delete", Convert.ToString(GrdDeprtment.CurrentRow.Cells[2].Value));
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult=="No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                //***Auto Complete
                                DataTable DtSelect = new DataTable();
                              
                                SW.SWSetAutoCompleteTextBox(TxtPrefix, DtSelect);
                                //*****//
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            
                            FillGrid();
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
                SW.SWRowHeaderNo(GrdDeprtment);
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
                SW.SWRowHeaderNo(GrdDeprtment);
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
            GrdDeprtment.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectMFGLocation("", "EditFill","");
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdDeprtment.Rows.Add();
                    GrdDeprtment.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["MfgType"].ToString();
                    GrdDeprtment.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["MfgPrefix"].ToString();
                    GrdDeprtment.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["MfgCode"].ToString();
                    GrdDeprtment.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["MfgName"].ToString();
                }
            }           
        }

        private void FrmDepartment_Activated(object sender, EventArgs e)
        {
           
        }

        //private void CmbDivision_SelectedIndexChanged(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (CmbType.Text != "")
        //        {
        //            txtDivsionCode.Text = SW.SWGet_Name("DivisionCode", "Tbl_Division", "DivisionName", CmbType.Text);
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

        private void CmbDivision_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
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

        private void CmbDivision_KeyPress(object sender, KeyPressEventArgs e)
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

        //private void CmbDivision_Enter(object sender, EventArgs e)
        //{
            //try
            //{
            //    String StrGradeName = "";
            //    DataTable Dt = new DataTable();
            //    Dt = BL.DivisionSelect("", "EditFill");
            //    CmbType.Items.Clear();
            //    if (Dt.Rows.Count > 1)
            //    {
            //        for (int i = 0; i < Dt.Rows.Count; i++)
            //        {
            //            StrGradeName = Dt.Rows[i]["DivisionName"].ToString();
            //            if (StrGradeName != "" && StrGradeName != null)
            //            {
            //                CmbType.Items.Add(StrGradeName);
            //            }
            //        }
            //    }
                
            //}
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }          
        //}

        private void TxtCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MFGLocation");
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

        private void TxtCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MFGLocation");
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

        private void TxtCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MFGLocation");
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

        private void TxtCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_MFGLocation", "MfgCode", TxtCode.Text) == false)
                        {
                            TxtCode.Text = "";
                            TxtName.Text = "";
                            TxtCode.Focus();
                            TxtName.Focus();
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

        private void FrmMFGLocation_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmMFGLocation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Department", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Department", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void FrmMFGLocation_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmMFGLocation_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdDeprtment);
                SW.SWRowHeaderNo(GrdDeprtment);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");


                FillGrid();
                CmbType.Focus();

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
