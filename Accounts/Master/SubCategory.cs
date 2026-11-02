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
    public partial class FrmSubCategory : Form
    {
        SWOTCommon sw = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult,TmpInc;
        SqlConnection con;
        SqlCommand cmd;
        //int incno;
        DataTable dt = new DataTable();
        SWOTCommon SW = new SWOTCommon();

        public FrmSubCategory()
        {
            InitializeComponent();
        }

        private void SubCategory_Load(object sender, EventArgs e)
        {
            sw.SWFormColor(this);
            sw.SWRowHeaderNocomp(grdSubCatList);
            sw.SWLabelColor(this);
            sw.SetFunctionalrights("Accounts", "Sub Category");
            sw.SWFormButtonStatus(this,"Save");
            FillGrid();
            CodeGen();
            txtSubCatName.Focus();
        }

        private void FillGrid()
        {
            con = sw.SwotConnection();
            con.Open();
            grdSubCatList.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SubCategory("", "", "", "","", "", "FillGrid");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        grdSubCatList.Rows.Add();
                        grdSubCatList[i + 1, 1] = dt.Rows[i]["SubCatCode"].ToString();
                        grdSubCatList[i + 1, 2] = dt.Rows[i]["SubCatName"].ToString();

                    }
                    sw.SWRowHeaderNocomp(grdSubCatList);
                }
            
            }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "CostCategory":
                    sw.SWComSearch("select SubCatCode,SubCatName from SubCategory ", "CostCategory", "SubCatCode", "SubCatName", this, "", "SubCat Code", "SubCat Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Cost":
                    sw.SWComSearch("select CostCategoryCode,CostCategoryName from Tbl_CostCategory ", "Cost", "CostCategoryCode", "CostCategoryName", this, "", "CostCategory Code", "CostCategory Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;


            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CostCategory":
                    txtSubCatName1.Text = FrmView.listvar;
                    break;
                case "Cost":
                    TxtCostCenterCode.Text = FrmView.listvar;
                    TxtCostCenterName.Text = FrmView.ListSubVar;
                    break;
            }
        }
        private void CodeGen()
        {
                string str1;
                string TmpStr;
                con = sw.SwotConnection();
                con.Open();
                str1 = "select MAX(IncNo) INCNO from SubCategory";
                cmd = new SqlCommand(str1, con);
                SqlDataReader dr = cmd.ExecuteReader();
                while (dr.Read())
                {
                    TmpStr = dr["IncNo"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String OperationCode = "SCC" + TmpInc;
                        txtSubCatCode.Text = OperationCode.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String OperationCode = "SCC" + TmpInc.ToString();
                        txtSubCatCode.Text = OperationCode.ToString();
                    }
                }
                sw.SwotConnection().Close();

        }

        private void btnSubmit_Click(object sender, EventArgs e)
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
                if (txtSubCatName.Text == "")
                {
                    MessageBox.Show("Sub Category Name should not be empty", sw.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtSubCatName.Focus();
                }
                else
                {
                    if (sw.ValidateForm (this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", sw.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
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
        private void ChangeRecord(String StrAction)
        {
            String StrFlagType = "";
            if (StrAction == "Save")
            {
                StrFlagType = "Insert";
                InsertSubCategory(StrFlagType);
            }
            else if (StrAction == "Update")
            {
                StrFlagType = "Update";
                InsertSubCategory(StrFlagType);
            }
        }
        private void InsertSubCategory(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            dt.Rows.Clear();

            dt = BL.SubCategory(txtSubCatCode.Text, txtSubCatName.Text,TxtCostCenterCode.Text, TmpInc, MdlAuto.StrUserName, sw.SWDateNow().ToString(), Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", sw.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                sw.SWCntrlsClear(this);
                sw.SetFunctionalrights("Accounts", "Sub Category");
                StrAction = "Save";
                sw.SWFormButtonStatus(this, "Save");
                FillGrid();
                txtSubCatName.Focus();
                CodeGen();
                //**Auto Complete//
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SubCategory("", "", "","", "","", "SubCatName");
                sw.SWSetAutoCompleteTextBox(txtSubCatName, DtSelect);
                //**End**//
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void btnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (sw.SWCallSave(this, StrAction))
                {
                    sw.SetFunctionalrights("Accounts", "Sub Category");
                    StrAction = "Cancel";
                    sw.SWFormButtonStatus(this, StrAction);
                    sw.SWCntrlsClear(this);
                    StrAction = "Save";
                    txtSubCatCode.Focus();
                    CodeGen();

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

        private void txtSubCatName1_TextChanged(object sender, EventArgs e)
        {
            if (txtSubCatName1.Text != "")
            {
                con = sw.SwotConnection();
                con.Open();
                grdSubCatList.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SubCategory(txtSubCatName1.Text,"","","","","", "TextChanged");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        grdSubCatList.Rows.Add();
                        grdSubCatList[i + 1, 1] = dt.Rows[i]["SubCatCode"].ToString();
                        grdSubCatList[i + 1, 2] = dt.Rows[i]["SubCatName"].ToString();
                    }
                }

                sw.SWRowHeaderNocomp(grdSubCatList);

            }
        }

        private void txtSubCatName1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CostCategory");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubCostCategory");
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

        private void txtSubCatName1_Enter(object sender, EventArgs e)
        {
            try
            {
                sw.VisibleF1Hlp(txtSubCatName1, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSubCatName1_Leave(object sender, EventArgs e)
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

        private void txtSubCatName1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CostCategory");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubCostCategory");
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

        private void txtSubCatName1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostCategory");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubCostCategory");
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

        private void grdSubCatList_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = grdSubCatList.Row;
                if (grdSubCatList.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (grdSubCatList.ColSel == 3)
                        {
                            sw.SetFunctionalrights("Accounts", "Sub Category");
                            //FrmSubCategory_Activated("", e);
                            StrAction = "Update";
                            DataTable dt = new DataTable();
                            dt = BL.SubCategory(Convert.ToString(grdSubCatList[selectedRow, 1]), "", "", "", MdlAuto.StrUserName, "", "Select");
                            txtSubCatCode.Text = Convert.ToString(grdSubCatList[selectedRow, 1]);
                            txtSubCatName.Text = Convert.ToString(grdSubCatList[selectedRow, 2]);
                            TxtCostCenterCode.Text = dt.Rows[0]["CostCategoryCode"].ToString();
                            TxtCostCenterName.Text = sw.SWGet_Name("CostCategoryName", "Tbl_CostCategory", "CostCategoryCode", TxtCostCenterCode.Text);
                            grdSubCatList.Col = 1;
                            sw.SWFormButtonStatus(this, "Update");
                        }

                        else if (grdSubCatList.ColSel == 4)
                        {
                            sw.SetFunctionalrights("Accounts", "Sub Category");
                            if (MessageBox.Show("Do you want to Delete the details?", sw.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SubCategory(Convert.ToString(grdSubCatList[selectedRow, 1]), "", "","", MdlAuto.StrUserName, "", "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", sw.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", sw.strCompanyName);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                FillGrid();
                                sw.SWCntrlsClear(this);
                                CodeGen();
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

        private void FrmSubCategory_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void FrmSubCategory_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            sw.SWCallSave(this, "EXIT");
            sw.SWFormButtonStatus(this, "Exit");
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                txtSubCatName1.Clear();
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

        private void txtSubCatName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtSubCatName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (sw.ChkRepeatData("SubCategory", "SubCatName", txtSubCatName.Text) == false)
                        {
                            txtSubCatName.Text = "";
                            txtSubCatName.Focus();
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

        private void TxtCostCenterName_DragDrop(object sender, DragEventArgs e)
        {

        }

        private void TxtCostCenterName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Cost");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubCostCategory");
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

        private void TxtCostCenterName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Cost");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubCostCategory");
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

        private void TxtCostCenterName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Cost");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SubCostCategory");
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

        private void TxtCostCenterName_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtCostCenterName_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void FrmSubCategory_KeyPress(object sender, KeyPressEventArgs e)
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
    }
}
