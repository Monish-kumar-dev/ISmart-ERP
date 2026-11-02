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
    public partial class FrmWorkCenter : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        public FrmWorkCenter()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmWorkCenter_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdWarehouse);
                SW.SWRowHeaderNo(GrdWarehouse);
                //SW.SetFunctionalrights("Marketing", "UOM");
                StrAction = "Save";
               // SW.SWFormButtonStatus(this, "Save");
                TxtUOMCode.Focus();
                FillGrid();
                AutoCompelete();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void AutoCompelete()
        {
            dt = BL.SelectFrmWorkCenter("", "AutoCompUomName");
            SW.SWSetAutoCompleteTextBox(TxtUOMName,dt);
        }


        private void TxtUOMCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtUOMCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_WorkCenterCategory", "WorkCenterCategoryCode", TxtUOMCode.Text) == false)
                        {
                            TxtUOMCode.Text = "";
                            TxtUOMCode.Focus();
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

        private void TXTUOMName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtUOMName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_WorkCenterCategory", "WorkCenterCategoryName", TxtUOMName.Text) == false)
                        {
                            TxtUOMName.Text = "";
                            TxtUOMName.Focus();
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
                if (TxtUOMCode.Text == "")
                {
                    MessageBox.Show("WorkCenter Category Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtUOMCode.Focus();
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertWorkCenter(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertWorkCenter(StrFlagtype);
            }
        }

        private void InsertWorkCenter(String Type)
        {

            dt = BL.WorkCenterMaster(TxtUOMCode.Text, TxtUOMName.Text, SWOT_MFG.MdlAuto.StrUserName, 
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type);   

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
               // SW.SetFunctionalrights("Marketing", "UOM");
                StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                TxtUOMCode.Focus();
                FillGrid();
                AutoCompelete();
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdWarehouse.Rows.Clear();
            dt = BL.SelectFrmWorkCenter("", "FillGrid");
            if (dt.Rows.Count>0)
            {
                for(int i=0;i<dt.Rows.Count;i++)
                {
                    GrdWarehouse.Rows.Add();
                    GrdWarehouse.Rows[i].Cells[0].Value = dt.Rows[i]["WorkCenterCategoryCode"].ToString();
                    GrdWarehouse.Rows[i].Cells[1].Value = dt.Rows[i]["WorkCenterCategoryName"].ToString();                  
                }
            }
            SW.SWRowHeaderNo(GrdWarehouse);
        }

        private void GrdWarehouse_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void GrdWarehouse_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdWarehouse);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdWarehouse_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdWarehouse);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSUOMCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSUOMCode_Leave(object sender, EventArgs e)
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

        private void TxtSUOMCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("WorkCenterMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkCenterMaster");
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "WorkCenterMaster":
                    SW.SWComSearch("select distinct WorkCenterCategoryCode,WorkCenterCategoryName from Tbl_WorkCenterCategory", "WorkCenterMaster", "WorkCenterCategoryCode", "WorkCenterCategoryName", this, "", "WorkCenter Category Code", "WorkCenter Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;       
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "WorkCenterMaster":
                    TxtSUOMCode.Text = FrmView.listvar;
                    break;       
            }
        }

        private void TxtSUOMCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSUOMCode.Text != "")
                {
                    dt = BL.SelectFrmWorkCenter(TxtSUOMCode.Text, "TextChanged");
                    if (dt.Rows.Count > 0)
                    {
                        GrdWarehouse.Rows.Clear();
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdWarehouse.Rows.Add();
                            GrdWarehouse.Rows[i].Cells[0].Value = dt.Rows[i]["WorkCenterCategoryCode"].ToString();
                            GrdWarehouse.Rows[i].Cells[1].Value = dt.Rows[i]["WorkCenterCategoryName"].ToString();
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

        private void TxtSUOMCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("WorkCenterMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkCenterMaster");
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

        private void TxtSUOMCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("WorkCenterMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "WorkCenterMaster");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                   // SW.SetFunctionalrights("Marketing", "UOM");
                    StrAction = "Cancel";
                  //  SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);                 
                    StrAction = "Save";
                    TxtUOMCode.Focus();
                    AutoCompelete();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSUOMCode.Clear();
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

        private void TxtUOMCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtUOMCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmUOM_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmUOM_FormClosing(object sender, FormClosingEventArgs e)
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
            //    SW.SetFunctionalrights("Marketing", "UOM");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
           //     SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmUOM_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "Warehouse", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "Warehouse", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void FrmWareHouse_Load_1(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdWarehouse);
                SW.SWRowHeaderNo(GrdWarehouse);
                //SW.SetFunctionalrights("Marketing", "UOM");
                StrAction = "Save";
                // SW.SWFormButtonStatus(this, "Save");
                TxtUOMCode.Focus();
                FillGrid();
                AutoCompelete();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdWarehouse_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdWarehouse.CurrentRow.Cells[0].Value) != "")
                {
                    //FrmUOM_Activated("", e);
                  //  SW.SetFunctionalrights("Marketing", "UOM");
                    if (GrdWarehouse.CurrentCell.ColumnIndex == 2)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtUOMCode.Text = Convert.ToString(GrdWarehouse.CurrentRow.Cells[0].Value);
                        TxtUOMName.Text = Convert.ToString(GrdWarehouse.CurrentRow.Cells[1].Value);
                      //  SW.SWFormButtonStatus(this, "Update");
                        TxtUOMName.Focus();
                     //TxtUOMCode.Enabled = false;
                    }

                    else if (GrdWarehouse.CurrentCell.ColumnIndex == 3)
                    {
                        // FrmUOM_Activated("", e);
                        //  SW.SetFunctionalrights("Marketing", "UOM");
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allowed", CompanyName);
                        //    return;
                        //}
                        if (SW.ChkReverseData("This WorkCenterCategoryCode", "Tbl_WorkCenter", "WorkCenterCategoryCode", Convert.ToString(GrdWarehouse.CurrentRow.Cells[0].Value), "", "", "WorkCenter"))
                        {

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.WorkCenterMaster(Convert.ToString(GrdWarehouse.CurrentRow.Cells[0].Value), "", "", "", "Delete");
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
                                AutoCompelete();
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

        private void TxtUOMCode_TextChanged(object sender, EventArgs e)
        {

        }
    }
}
