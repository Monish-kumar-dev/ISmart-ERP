using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmMaterialCategory : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        public FrmMaterialCategory()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmUOM_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdMaterialCategory);
                SW.SWRowHeaderNo(GrdMaterialCategory);
                SW.SetFunctionalrights("Costing", "Material Category");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtMaterialCode.Focus();
                FillGrid();
                //AutoCompelete();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //public void AutoCompelete()
        //{
        //    dt = BL.SelectUOMMaster("", "AutoCompUomName");
        //    SW.SWSetAutoCompleteTextBox(TxtUOMName, dt);
        //}


        private void TxtUOMCode_Validated(object sender, EventArgs e)
        {

        }

        //public void ChangeRecord(String StrAction)
        //{
        //    String StrFlagtype = "";
        //    if (StrAction == "Save")
        //    {
        //        StrFlagtype = "Insert";
        //        InsertUOM(StrFlagtype);
        //    }
        //    else if (StrAction == "Update")
        //    {
        //        StrFlagtype = "Update";
        //        InsertUOM(StrFlagtype);
        //    }
        //}


        private void FillGrid()
        {
            GrdMaterialCategory.Rows.Clear();
            dt = BL.MaterialCategoryDetails("all", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdMaterialCategory.Rows.Add();
                    GrdMaterialCategory.Rows[i].Cells[0].Value = dt.Rows[i]["CategoryCode"].ToString();
                    GrdMaterialCategory.Rows[i].Cells[1].Value = dt.Rows[i]["CategoryName"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdMaterialCategory);
        }

        private void GrdUOM_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdMaterialCategory.CurrentRow.Cells[0].Value) != "")
                {
                    //FrmUOM_Activated("", e);
                    SW.SetFunctionalrights("Costing", "Material Category");
                    if (GrdMaterialCategory.CurrentCell.ColumnIndex == 2)
                    {
                        StrAction = "Update";
                        TxtMaterialCode.Text = Convert.ToString(GrdMaterialCategory.CurrentRow.Cells[0].Value);
                        TxtMaterialName.Text = Convert.ToString(GrdMaterialCategory.CurrentRow.Cells[1].Value);
                        SW.SWFormButtonStatus(this, "Update");
                        TxtMaterialName.Focus();
                    }

                    else if (GrdMaterialCategory.CurrentCell.ColumnIndex == 3)
                    {
                        // FrmUOM_Activated("", e);
                        SW.SetFunctionalrights("Costing", "Material Category");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            //DeleteDtData = BL.UOMMaster(Convert.ToString(GrdUOM.CurrentRow.Cells[0].Value), "", "", "","Delete");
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
                            // AutoCompelete();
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

        private void GrdUOM_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdMaterialCategory);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdUOM_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdMaterialCategory);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void TxtSUOMCode_Enter(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        LblHelp.Visible = true;
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        //private void TxtSUOMCode_Leave(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        LblHelp.Visible = false;
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "CategoryCode":
                    SW.SWComSearch("select distinct CategoryCode,CategoryName from Tbl_MaterialCategoryNew", "CategoryCode", "CategoryCode", "CategoryName", this, "", "Category Code", "Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                //case "RUOMMaster":
                //    SW.SWComSearch("select distinct CategoryCode,CategoryName from Tbl_MaterialCategoryNew", "RUOMMaster", "CategoryCode", "CategoryName", this, "", "Category Code", "Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CategoryCode":
                    TxtSCategoryCode.Text = FrmView.listvar;
                    break;
                //case "RUOMMaster":
                //    TxtSCategoryCode1.Text = FrmView.listvar;
                //    break;
            }
        }

        private void TxtSUOMCode_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSUOMCode.Text != "")
            //    {
            //        dt = BL.SelectUOMMaster("", "TextChanged");
            //        if (dt.Rows.Count > 0)
            //        {
            //            for (int i = 0; i < dt.Rows.Count; i++)
            //            {
            //                GrdUOM.Rows.Add();
            //                GrdUOM.Rows[i].Cells[0].Value = dt.Rows[i]["UOMCode"].ToString();
            //                GrdUOM.Rows[i].Cells[1].Value = dt.Rows[i]["UOMName"].ToString();
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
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
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmUOM_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "UOM", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "UOM", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void GrpEdit_Enter(object sender, EventArgs e)
        {

        }
        
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertLocation(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertLocation(StrFlagtype);
            }
        }

        private void InsertLocation(String Type)
        {
            if (StrAction == "Save")
            {
                dt = BL.InsertMaterialCategoryDetails("I", TxtMaterialCode.Text, TxtMaterialName.Text, SWOT_MFG.MdlAuto.StrUserName, 1, 1);
            }
            else
            {
                dt = BL.InsertMaterialCategoryDetails("U", TxtMaterialCode.Text, TxtMaterialName.Text, SWOT_MFG.MdlAuto.StrUserName, 1, 1);
            }

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Costing", "Material Category");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                SW.SWFormButtonStatus(this, "Save");
                TxtMaterialCode.Focus();
                FillGrid();
                TxtMaterialCode.Enabled = true;

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click_1(object sender, EventArgs e)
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
                if (TxtMaterialCode.Text == "")
                {
                    MessageBox.Show("Material Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtMaterialCode.Focus();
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

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Costing", "Material Category");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtMaterialCode.Focus();
                    BtnSubmit.Text = "&Submit";
                    TxtMaterialCode.Enabled = true;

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

        private void TxtMaterialName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtMaterialName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_MaterialCategoryNew", "CategoryName", TxtMaterialName.Text) == false)
                        {
                            TxtMaterialName.Text = "";
                            TxtMaterialName.Focus();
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

        private void TxtMaterialCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtMaterialCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_MaterialCategoryNew", "CategoryCode", TxtMaterialCode.Text) == false)
                        {
                            TxtMaterialCode.Text = "";
                            TxtMaterialCode.Focus();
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {

                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);

                    }
                }
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);

                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");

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

        private void TxtSCategoryCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCategoryCode.Text != "")
                {
                    GrdMaterialCategory.Rows.Clear();
                    DataTable selectDtData = new DataTable();
                    dt = BL.MaterialCategoryDetails("S1", TxtSCategoryCode.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdMaterialCategory.Rows.Add();
                            GrdMaterialCategory.Rows[i].Cells[0].Value = dt.Rows[i]["CategoryCode"].ToString();
                            GrdMaterialCategory.Rows[i].Cells[1].Value = dt.Rows[i]["CategoryName"].ToString();
                        }
                        SW.SWRowHeaderNo(GrdMaterialCategory);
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

        private void BtnShowAll_Click_1(object sender, EventArgs e)
        {
            FillGrid();
            TxtSCategoryCode.Clear();
        }

        private void TxtSCategoryCode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtSCategoryCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CategoryCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaterialCategory");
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

        private void TxtSCategoryCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CategoryCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaterialCategory");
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

        private void TxtSCategoryCode_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtSCategoryCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void GrdMaterialCategory_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdMaterialCategory.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdMaterialCategory.CurrentCell.ColumnIndex == 2)
                    {
                        StrAction = "Update";

                        BtnSubmit.Text = "&Update";
                        TxtMaterialCode.Text = Convert.ToString(GrdMaterialCategory.CurrentRow.Cells[0].Value);
                        TxtMaterialName.Text = Convert.ToString(GrdMaterialCategory.CurrentRow.Cells[1].Value);
                        SW.SWFormButtonStatus(this, "Update");
                        tabControl1.SelectedTab = tabPage1;
                        TxtMaterialCode.Enabled = false;
                    }
                    else if (GrdMaterialCategory.CurrentCell.ColumnIndex == 3)
                    {
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allow", CompanyName);
                        //    return;
                        //}
                        StrAction = "Delete";
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable dt = new DataTable();
                            dt = BL.InsertMaterialCategoryDetails("D", Convert.ToString(GrdMaterialCategory.CurrentRow.Cells[0].Value), "", SWOT_MFG.MdlAuto.StrUserName, 1, 1);
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(dt);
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

        private void TxtMaterialCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.SpaceValidate(TxtMaterialCode, e);
            SW1.charValidate(TxtMaterialName, e);
        }

        private void TxtMaterialName_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW1.SpaceValidate(TxtMaterialName, e);
            SW1.charValidate(TxtMaterialName, e);
        }

        private void TxtSCategoryCode1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RUOMMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaterialCategory");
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

        private void TxtSCategoryCode1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RUOMMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaterialCategory");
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

        private void TxtSCategoryCode1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RUOMMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MaterialCategory");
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
    }
}

