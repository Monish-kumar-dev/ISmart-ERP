using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SWOT_MFG;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmMayaModules : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        String TmpInc;
        SqlConnection con;
        SqlCommand cmd;
        DataTable dt = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmMayaModules()
        {
            InitializeComponent();
        }

        private void AutoModuleCode()
        {
            if (BtnAdd.Text == "&Submit")
            {
                
                string str1;
                string TmpStr;
                con = SW.SwotConnection();
                con.Open();
                str1 = "SELECT MAX(ModuleSlNo) ModuleNo FROM ModuleDetails";
                cmd = new SqlCommand(str1, con);
                SqlDataReader dr = cmd.ExecuteReader();
                while (dr.Read())
                {
                    TmpStr = dr["ModuleNo"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TxtModuleNo.Text = "1";
                        TxtUINo.Text = "1";
                    }
                    else
                    {
                        TmpInc = Convert.ToString(Convert.ToInt64(TmpStr) + 1);
                        TxtModuleNo.Text = TmpInc;
                        TxtUINo.Text = TmpInc;
                    }
                }
                SW.SwotConnection().Close();
            }
        }

        private void FrmMayaModules_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Admin", "Module Details");
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            FillGrid("Modules");
            AutocompleteModule();
            LblHelp.Visible = false;
        }

        private void FillGrid(String Type)
        {
            con = SW.SwotConnection();
            con.Open();
            GrdModules.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Type == "Modules")
            {

                dt = BL.SelectModuleMaster("", "Modules", "", "", "");
            }

            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdModules.Rows.Add();
                    GrdModules[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdModules[i + 1, 1] = dt.Rows[i]["Module"].ToString();
                    GrdModules[i + 1, 2] = dt.Rows[i]["Module No"].ToString();
                }
            }

        }

        private void FillGrid1(String Type)
        {
            con = SW.SwotConnection();
            con.Open();
            GrdUI.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Type == "UIModules")
            {

                dt = BL.SelectModuleMaster("", "UIModules", "", "", "");
            }
            else
            {

                dt = BL.SelectModuleMaster("", "UIModules1", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            }

            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdUI.Rows.Add();
                    GrdUI[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdUI[i + 1, 1] = dt.Rows[i]["Module"].ToString();
                    GrdUI[i + 1, 2] = dt.Rows[i]["Module No"].ToString();
                    GrdUI[i + 1, 3] = dt.Rows[i]["Type"].ToString();
                    GrdUI[i + 1, 4] = dt.Rows[i]["Parent"].ToString();
                }
            }

        }

        private void TxtModuleName_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.AllowAlphaNumeric(TxtModuleName, e);
            //SW.charValidate(TxtModuleName, e);
        }

        private void TxtModuleName_TextChanged(object sender, EventArgs e)
        {
            TxtModuleName.Text = TxtModuleName.Text.TrimStart();
        }

        private void BtnAdd_Click(object sender, EventArgs e)
        {
            SaveModule();
        }

        public void AutocompleteModule()
        {

            DataTable dt = new DataTable();
            dt = BL.SelectModuleMaster("", "AutoComplete", "", "", "");
            SW.SWSetAutoCompleteTextBox(TxtModuleName, dt);

        }

        public void SaveModule()
        {
            if (String.IsNullOrEmpty(TxtModuleName.Text))
            {
                MessageBox.Show("Module Name Cannot Be Empty", SW.strCompanyName);
            }
            else
                if (SW.ValidateForm(this))
                {
                    String TempModuleNo = SW.SWGet_Name("ModuleSlNo", "ModuleDetails", "ModuleDescription", TxtModuleName.Text.Trim());
                    if (String.IsNullOrEmpty(TempModuleNo))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            AutoModuleCode();
                            ChangeRecordModule(StrAction);
                            AutocompleteModule();
                            FillGrid("Modules");
                        }
                    }
                    else
                    {
                        MessageBox.Show("Module " + TxtModuleName.Text.Trim() + " Already Exists with Sl No. " + TempModuleNo);
                    }
                    //SW.SWRowHeaderNocomp(GrdComplaintMaster);
                }
        }

        public void SaveUI()
        {
            if (String.IsNullOrEmpty(TxtModuleName1.Text))
            {
                MessageBox.Show("Please Select a Module Name", SW.strCompanyName);
            }
            else if (String.IsNullOrEmpty(cmbUIType.Text))
            {
                MessageBox.Show("Please select a UI Type", SW.strCompanyName);
            }
            else if (String.IsNullOrEmpty(TxtUIName.Text))
            {
                MessageBox.Show("Please enter a UI Name", SW.strCompanyName);
            }

            else
            {
                String tempSlNo = SW.SWGet_Name("ModuleSlNo", "ModuleDetails", "ModuleDescription", TxtUIName.Text.Trim());
                if (String.IsNullOrEmpty(tempSlNo))
                {
                    AutoModuleCode();
                    ChangeRecordUI(StrAction);
                    FillGrid1("Fill");
                }
                else
                {
                    MessageBox.Show("UI " + TxtUIName.Text.Trim() + " Already Exists With Sl No." + tempSlNo + " in " + TxtModuleName2.Text, SW.strCompanyName);
                }
            }
        }

        public void ChangeRecordModule(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertModule(StrFlagtype);
            }
        }

        public void ChangeRecordUI(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertUI(StrFlagtype);
            }
        }

        private void InsertModule(String Type)
        {
            if (TxtModuleNo.Text != "")
            {
                dt.Rows.Clear();
                dt = BL.ModuleMaster(TxtModuleNo.Text, TxtModuleName.Text, "0", "Module", SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), Type);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show(TxtModuleName.Text + " " + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Admin", "Module Details");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtModuleName.Focus();
                    FillGrid("Modules");
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
                }
            }
            else
            {
                MessageBox.Show("Module No Should Not Be Empty");
            }

        }


        private void InsertUI(String Type)
        {
            if (TxtUINo.Text != "")
            {
                dt.Rows.Clear();
                dt = BL.ModuleMaster(TxtUINo.Text, TxtUIName.Text, TxtModuleName1.Text, cmbUIType.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), Type);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show(TxtUIName.Text + " Saved Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtUIName.Focus();
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
                }
            }
            else
            {
                MessageBox.Show("UI No Should Not Be Empty");
            }

        }

        private void GrdModules_Click(object sender, EventArgs e)
        {
            int selectedRow = GrdModules.MouseRow;

            if (selectedRow >= 1)
            {
                if (GrdModules.ColSel == 3)
                {
                    if (SW.ChkReverseDataService("Cannot Delete Module. Module No.", "ModuleDetails", "ParentId", Convert.ToString(GrdModules[selectedRow, 2]), "", "", "Other UI Modules", Convert.ToString(GrdModules[selectedRow, 2]) + ":" + Convert.ToString(GrdModules[selectedRow, 1])))
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectModuleMaster(Convert.ToString(GrdModules[selectedRow, 2]), "Delete", "", "", "");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            } SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            FillGrid("Modules");
                        }
                    }
                }
                //SW.SWRowHeaderNocomp(GrdComplaintMaster);
            }
        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "Module":
                    SW.SWComSearch("UserRights", "MODULE", "Module", "", "", "", "", "", "", "", "", "");
                    break;

                case "Module1":
                    SW.SWComSearch("UserRights", "MODULE", "Module1", "", "", "", "", "", "", "", "", "");
                    break;

                case "UI":
                    SW.SWComSearch("UserRights", "UI", "UI", "", "", "", "", "", "", "", "", "");
                    break;
            }

        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Module":
                    TxtSModuleNo.Text = FrmViewNew.listvar;
                    break;
                case "Module1":
                    TxtModuleName2.Text = SW.SWGet_Name("ModuleDescription", "ModuleDetails", "ModuleSlNo", FrmViewNew.listvar);
                    TxtModuleName1.Text = FrmViewNew.listvar;
                    break;
                case "UI":
                    txtSUINo.Text = FrmViewNew.listvar;
                    txtSUINo1.Text = SW.SWGet_Name("ModuleDescription", "ModuleDetails", "ModuleSlNo", FrmViewNew.listvar);
                    break;
            }
        }
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid("Modules");
            TxtSModuleNo.Text = "";
        }

        private void TxtModuleNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSModuleNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Module");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MODULEMASTER");
            FrmV.ShowDialog(this);
        }

        private void TxtSModuleNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtSModuleNo.Text != "")
            {
                con = SW.SwotConnection();
                con.Open();
                GrdModules.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectModuleMaster(TxtSModuleNo.Text, "TextChanged", "", "", "");

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdModules.Rows.Add();
                        GrdModules[i + 1, 1] = dt.Rows[i]["Module"].ToString();
                        GrdModules[i + 1, 2] = dt.Rows[i]["Module No"].ToString();
                    }
                }

                SW.SWRowHeaderNocomp(GrdModules);

            }
        }



        private void TxtSModuleNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Module");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MODULEMASTER");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtSModuleNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Module");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MODULEMASTER");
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


        private void TxtModuleName1_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Module1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MODULEMASTER");
            FrmV.ShowDialog(this);
        }

        private void TxtModuleName1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Module1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MODULEMASTER");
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

        private void TxtModuleName1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Module1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MODULEMASTER");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }
        private void TxtSModuleNo_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtSModuleNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectModuleMaster("", "UIModules", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }

        private void tabMain_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabMain.SelectedTab == tabModule)
            {
                FillGrid("Modules");
            }
            else if (tabMain.SelectedTab == tabUIModule)
            {
                //cmbUIType.SelectedText = "Master";
                TxtPageNo.Text = "1";
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                groupBox6.Visible = true;
                FillGrid1("Fill");
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1("Fill");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1("Fill");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1("Fill");

            }

        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1("Fill");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
                {
                    MessageBox.Show(" Maximum pages are " + TotalPage + "");
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                }
            }
            else
            {
                TxtPageNo.Clear();
                TxtPageNo.Focus();
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid1("Fill");
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            groupBox6.Visible = true;
            SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            TxtPageNo.Text = "1";
            FillGrid1("Fill");
            TxtPageNo_Validated("", e);
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtPageNo.Text, e);
        }




        private void cmbUIType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void cmbUIType_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void BtnAdd1_Click(object sender, EventArgs e)
        {
            SaveUI();
        }

        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Admin", "Module Details");
        }

        private void GrdUI_Click(object sender, EventArgs e)
        {
            int selectedRow = GrdUI.MouseRow;

            if (selectedRow >= 1)
            {
                if (GrdUI.ColSel == 5)
                {

                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.SelectModuleMaster(Convert.ToString(GrdUI[selectedRow, 2]), "Delete", "", "", "");
                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        if (StrDeleteErrorResult == "No Error")
                        {
                            MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                        }
                        else
                        {
                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                        } SW.SWCntrlsClear(this);
                        SW.SWFormButtonStatus(this, "Save");
                        FillGrid1("Fill");
                    }
                }
            }



        }

        private void txtSUINo_TextChanged(object sender, EventArgs e)
        {
            if (txtSUINo.Text != "")
            {
                con = SW.SwotConnection();
                con.Open();
                GrdUI.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectModuleMaster(txtSUINo.Text, "TextChanged1", "", "", "");

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdUI.Rows.Add();
                        GrdUI[i + 1, 1] = dt.Rows[i]["Module"].ToString();
                        GrdUI[i + 1, 2] = dt.Rows[i]["Module No"].ToString();
                        GrdUI[i + 1, 3] = dt.Rows[i]["Type"].ToString();
                        GrdUI[i + 1, 4] = dt.Rows[i]["Parent"].ToString();
                    }
                }

                SW.SWRowHeaderNocomp(GrdUI);

            }
        }

        private void txtSUINo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("UI");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MODULEMASTER");
            FrmV.ShowDialog(this);
        }

        private void txtSUINo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("UI");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MODULEMASTER");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void txtSUINo_KeyUp(object sender, KeyEventArgs e)
        {

        }

        private void txtSUINo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("UI");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MODULEMASTER");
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

        private void BtnShowAll1_Click(object sender, EventArgs e)
        {
            groupBox6.Visible = false;
            txtSUINo.Clear();
            txtSUINo1.Clear();
            FillGrid1("UIModules");
        }

        private void CmbPageSize_Enter(object sender, EventArgs e)
        {
            groupBox6.Visible = true;
        }

        private void TxtUIName_KeyPress(object sender, KeyPressEventArgs e)
        {
           // e.Handled = !(char.IsLetter(e.KeyChar) || e.KeyChar == (char)Keys.Back || (Keys)e.KeyChar == Keys.Space || (char.IsDigit(e.KeyChar)));
           // e.Handled = !char.IsLetter(e.KeyChar) && !char.IsDigit(e.KeyChar);
        }
    }
}
