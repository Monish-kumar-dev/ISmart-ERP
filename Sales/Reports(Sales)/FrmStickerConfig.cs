using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmStickerConfig : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;    
         

        public FrmStickerConfig()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmStickerConfig_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                FillGrid();
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void TxtProdCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StickerConfig");
                        FrmV.ShowDialog(this);
                        //CodeGen();
                        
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

        private void TxtProdCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StickerConfig");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //CodeGen();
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

        private void TxtProdName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StickerConfig");
                        FrmV.ShowDialog(this);
                        //CodeGen();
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

        private void TxtProdName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StickerConfig");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //CodeGen();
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

        public void Callsearch(string _strOpt)
        {
            //String StrSql;
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Category":
                    //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct SubGroupCode,SubGroupName from Tbl_ItemSubGroup where MainGroupCode='FG'", "Category", "SubGroupCode", "SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Item":
                    //   SW.SWComSearch("select a.ProductCode,a.ProductName,b.UOM,b.Cost from  ViwWoVsInvPnd a, ViwItem b  where a.ProductCode=b.ItemCode and a.CustCode='"+ TxtCustCode.Text +"' ", "product", "a.ProductCode", "a.ProductName", this, "where", "Product Code", "Product Name ", "Desc", "b.UOM", "UOM", "b.Cost", "Cost", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct ItemCode,ItemName,UOM,Model from ViwItem Where MainGroup = 'FG'  and SubGroup = '" + TxtProdCategoryCode.Text + "'", "Item", "ItemCode", "ItemName", this, "where", "Product Code", "Product Name ", "Desc", "UOM", "UOM", "Model", "Model", "", "", "", "", "", "", "", 0, "");
                    break;
                case "SItem":
                    //   SW.SWComSearch("select a.ProductCode,a.ProductName,b.UOM,b.Cost from  ViwWoVsInvPnd a, ViwItem b  where a.ProductCode=b.ItemCode and a.CustCode='"+ TxtCustCode.Text +"' ", "product", "a.ProductCode", "a.ProductName", this, "where", "Product Code", "Product Name ", "Desc", "b.UOM", "UOM", "b.Cost", "Cost", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct ItemCode,ItemName,UOM,Model from ViwItem Where ItemCode in (Select ItemCode from Tbl_StickerConfig Where ItemStatus = 'A') ", "Item", "ItemCode", "ItemName", this, "where", "Product Code", "Product Name ", "Desc", "UOM", "UOM", "Model", "Model", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                //string strPPC;
                //string strMRP;
                //string strBurners;
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "Category":
                        TxtProdCategoryCode.Text = FrmView.listvar;
                        TxtProdCategory.Text = FrmView.ListSubVar;

                        TxtProdCode.Text = string.Empty;
                        TxtProdName.Text = string.Empty;
                        TxtModel.Text = string.Empty;
                        TxtPPC.Text = string.Empty;
                        TxtMRPProductName.Text = string.Empty;
                        TxtBurners.Text = string.Empty;
                        break;
                    case "Item":
                        if (tbCtrlStickerConfig.SelectedTab.Name == "Add")
                        {
                            TxtProdCode.Text = FrmView.listvar;
                            TxtProdName.Text = FrmView.ListSubVar;
                            TxtModel.Text = FrmView.ListSubVar2;
                        }
                        else
                        {
                            TxtSProdCode.Text = FrmView.listvar;
                            TxtSProdName.Text = FrmView.ListSubVar;
                        }
                        //SqlConnection con = SW.SwotConnection();
                        //con.Open();
                        //SqlCommand cmd = new SqlCommand("Select Convert(Nvarchar,PPC) As PPC,Convert(Nvarchar,MRP) As MRP,Convert(Nvarchar,IsNull(Burners,0)) As Burners from Tbl_ItemPPC Where ItemStatus = 'A' and ItemCode = '" + TxtProdCode.Text + "'", con);
                        //SqlDataReader TheReader = cmd.ExecuteReader();
                        //if (TheReader.Read())
                        //{
                        //    strPPC = TheReader.GetString(0);
                        //    strMRP = TheReader.GetString(1);
                        //    strBurners = TheReader.GetString(2);
                        //    TxtPPC.Text = strPPC;
                        //    TxtMRP.Text = strMRP;
                        //    TxtBurners.Text = strBurners;
                        //}
                        //TheReader.Close();
                        //con.Close();
                        break;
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

                // Validation Part to be updated here...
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertStickerConfig(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertStickerConfig(StrFlagtype);
            }
        }

        private void InsertStickerConfig(String Type)
        {
            dt.Rows.Clear();

            dt = BL.StickerConfig(TxtProdCode.Text, TxtPPC.Text, TxtBurners.Text, TxtMRPProductName.Text, TxtContents.Text, TxtSlNoDescrip.Text, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), SWOT_MFG.MdlAuto.StrUserName, Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("Saved Successfully!!", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtProdCategory.Focus();

                ////***Auto Complete
                //DataTable DtSelect = new DataTable();
                //DtSelect = BL.SelectSubGroupMaster("", "SubGroupAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtSubGroupName, DtSelect);
                ////*****//
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FrmStickerConfig_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FillGrid()
        {
            GridItem.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            dt = BL.SelectStickerConfig("", "FillGrid");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridItem.Rows.Add();
                    GridItem.Rows[i].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
                    GridItem.Rows[i].Cells[1].Value = dt.Rows[i]["ItemName"].ToString();
               }
            }
        }
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                //TxtSSubGroupName.Clear();
                TxtSProdCode.Clear();
                TxtSProdName.Clear();  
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

        private void DisplayStickerConfig(String ItemCode, String Type)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectStickerConfig(ItemCode, Type);
                if (dt.Rows.Count > 0)
                {
                    TxtProdCategoryCode.Text = dt.Rows[0]["SubGroupCode"].ToString();
                    TxtProdCategory.Text = dt.Rows[0]["SubGroupName"].ToString();
                    TxtProdCode.Text = dt.Rows[0]["ItemCode"].ToString();
                    TxtProdName.Text = dt.Rows[0]["ItemName"].ToString();
                    TxtModel.Text = dt.Rows[0]["Model"].ToString();
                    TxtBurners.Text = dt.Rows[0]["Burners"].ToString();
                    TxtMRPProductName.Text = dt.Rows[0]["ProductName"].ToString();
                    TxtContents.Text = dt.Rows[0]["Contents"].ToString();
                    TxtSlNoDescrip.Text = dt.Rows[0]["SlNoDescrip"].ToString();
                    TxtPPC.Text = dt.Rows[0]["PPC"].ToString();                    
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

        private void GridItem_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GridItem.CurrentRow.Cells[0].Value) != "")
                {
                    if (GridItem.CurrentCell.ColumnIndex == 2)
                    {
                        FrmStickerConfig_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtProdCode.Text = Convert.ToString(GridItem.CurrentRow.Cells[0].Value);                        
                        TxtProdName.Text = Convert.ToString(GridItem.CurrentRow.Cells[1].Value);

                        DisplayStickerConfig(Convert.ToString(GridItem.CurrentRow.Cells[0].Value),  "Select");

                        tbCtrlStickerConfig.SelectedTab = Add;
                        //TxtSubGroup.Focus();

                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GridItem.CurrentCell.ColumnIndex == 3)
                    {
                        FrmStickerConfig_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectStickerConfig(Convert.ToString(GridItem.CurrentRow.Cells[0].Value), "Delete");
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
                    TxtProdCategory.Focus();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString(), this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FrmStickerConfig_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Group Master", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSProdCode_TextChanged(object sender, EventArgs e)
        {
            GridItem.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            dt = BL.SelectStickerConfig(TxtSProdCode.Text, "TextChanged");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridItem.Rows.Add();
                    GridItem.Rows[i].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
                    GridItem.Rows[i].Cells[1].Value = dt.Rows[i]["ItemName"].ToString();
                }
            }
        }

        private void TxtSProdCode_Enter(object sender, EventArgs e)
        {
            try
            {
                //LblHelp.Visible = true;
                SW.VisibleF1Hlp(TxtSProdCode, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StickerConfig");
                        FrmV.ShowDialog(this);
                        //CodeGen();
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

        private void TxtSProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StickerConfig");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    //CodeGen();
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
