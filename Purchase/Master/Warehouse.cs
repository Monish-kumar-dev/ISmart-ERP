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
    public partial class Warehouse : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        public Warehouse()
        {
            InitializeComponent();
        }

        
        private void TxtUOMCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Warehouse");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Ware");
            FrmV.ShowDialog(this);
        }

        private void TxtUOMCode_Enter(object sender, EventArgs e)
        {
            if (TxtUOMCode.Text == "Press F1 For Choose")
            {
                TxtUOMCode.Text = "";
                TxtUOMCode.ForeColor = Color.Black;
            }
        }

        private void TxtUOMCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Warehouse");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Ware");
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

        private void TxtUOMCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Warehouse");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Ware");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtUOMCode_Leave(object sender, EventArgs e)
        {
            if (TxtUOMCode.Text.Length == 0)
            {
                TxtUOMCode.Text = "Press F1 For Choose";
                TxtUOMCode.ForeColor = Color.LightGray;
            }
        }

        private void Warehouse_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdWare);
                SW.SWRowHeaderNo(GrdWare);
                //SW.SetFunctionalrights("Marketing", "UOM");
                StrAction = "Save";
                // SW.SWFormButtonStatus(this, "Save");
                TxtUOMCode.Focus();
               // FillGrid();
               // AutoCompelete();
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
                InsertWarehouse(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertWarehouse(StrFlagtype);
            }
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Warehouse":
                    SW.SWComSearch("select distinct WarehouseCategoryCode,WarehouseCategoryName from Tbl_Warehouse", "Warehouse", "WarehouseCategoryCode", "WarehouseCategoryName", this, "", "Warehouse Category Code", "Warehouse Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Ware":
                    //SW.SWComSearch("select distinct ProductNo,ProductName,a.Uom from Tbl_ProductDetailsHd a where 1=1", "Product", "a.ProductNo", "a.ProductName", this, "where", "Product Code", "Product Name", "Desc", "a.UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("select distinct WarehouseCode,WarehouseName,b.WarehouseCategoryName from Tbl_Ware a,Tbl_Warehouse b where 1=1 and a.WarehouseCategoryCode=b.WarehouseCategoryCode", "Ware", "a.WarehouseCode", "a.WarehouseName", this, "where", "WarehouseCode", "WarehouseName", "Asc", "b.WarehouseCategoryName", "WarehouseCategoryName", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Warehouse":
                    TxtUOMCode.Text = FrmView.listvar;
                    TxtUOMName.Text = FrmView.ListSubVar;
                    break;

                case "Ware":
                    Txtsearch.Text = FrmView.listvar;
                    break;   
               
            }
        }
        private void InsertWarehouse(String Type)
        {

            dt = BL.WarehouseMaster1(TxtUOMCode.Text, Txtware.Text,Txtwarename.Text,"", SWOT_MFG.MdlAuto.StrUserName,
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
                StrAction = "Save";
                Btnsubmit.Text = "&Submit";
               // AutoCompelete();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }
        private void Txtsearch_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (Txtsearch.Text != "")
                {
                    dt = BL.SelectWarehouseMaster1(Txtsearch.Text, "TextChanged");
                    if (dt.Rows.Count > 0)
                    {
                        GrdWare.Rows.Clear();
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdWare.Rows.Add();
                            GrdWare.Rows[i].Cells[0].Value = dt.Rows[i]["WarehouseCode"].ToString();
                            GrdWare.Rows[i].Cells[1].Value = dt.Rows[i]["WarehouseName"].ToString();
                            GrdWare.Rows[i].Cells[2].Value = dt.Rows[i]["WarehouseCategoryName"].ToString();
                            GrdWare.Rows[i].Cells[3].Value = dt.Rows[i]["WarehouseCategoryCode"].ToString();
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

        private void Txtsearch_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Ware");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Ware");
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

        private void Txtsearch_Enter(object sender, EventArgs e)
        {
            try
            {
                //LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Txtsearch_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Ware");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Ware");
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

        private void Txtsearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Ware");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Ware");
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

        private void Txtsearch_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblHelp.Visible = false;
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
            GrdWare.Rows.Clear();
            dt = BL.SelectWarehouseMaster1("", "FillGrid");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdWare.Rows.Add();
                    GrdWare.Rows[i].Cells[0].Value = dt.Rows[i]["WarehouseCode"].ToString();
                    GrdWare.Rows[i].Cells[1].Value = dt.Rows[i]["WarehouseName"].ToString();
                    GrdWare.Rows[i].Cells[2].Value = dt.Rows[i]["WarehouseCategoryName"].ToString();
                    GrdWare.Rows[i].Cells[3].Value = dt.Rows[i]["WarehouseCategoryCode"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdWare);
        }

        private void GrdWare_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdWare.CurrentRow.Cells[0].Value) != "")
                {
                    //FrmUOM_Activated("", e);
                    //  SW.SetFunctionalrights("Marketing", "UOM");
                    if (GrdWare.CurrentCell.ColumnIndex == 4)
                    {
                        StrAction = "Update";
                        Btnsubmit.Text = "&Update";
                        Txtware.Text = Convert.ToString(GrdWare.CurrentRow.Cells[0].Value);
                        Txtwarename.Text = Convert.ToString(GrdWare.CurrentRow.Cells[1].Value);
                        TxtUOMName.Text = Convert.ToString(GrdWare.CurrentRow.Cells[2].Value);
                        TxtUOMCode.Text = Convert.ToString(GrdWare.CurrentRow.Cells[3].Value);
                        TbctrlCus.SelectedTab = ADD;
                        TxtUOMCode.Enabled = false;
                        //  SW.SWFormButtonStatus(this, "Update");
                       // TxtUOMName.Focus();
                        //TxtUOMCode.Enabled = false;
                    }

                    else if (GrdWare.CurrentCell.ColumnIndex == 5)
                    {
                        // FrmUOM_Activated("", e);
                        //  SW.SetFunctionalrights("Marketing", "UOM");
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allowed", CompanyName);
                        //    return;
                        //}
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.WarehouseMaster1("",Convert.ToString(GrdWare.CurrentRow.Cells[0].Value),"", "", "", "", "Delete");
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
                          //  AutoCompelete();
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

        

        private void GrdWare_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdWare);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdWare_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdWare);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Btnshowall_Click(object sender, EventArgs e)
        {
        }

        private void Btnsubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (Btnsubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtUOMCode.Text == "")
                {
                    MessageBox.Show("Warehouse Category Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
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

        private void Btncancel_Click_1(object sender, EventArgs e)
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
                    StrAction = "Save";
                    Btnsubmit.Text = "&Submit";
                    //AutoCompelete();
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

        private void Warehouse_FormClosing(object sender, FormClosingEventArgs e)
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
                Btncancel_Click_1("Cancel", e);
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

        private void ADD_Click(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {

            try
            {
                Txtsearch.Clear();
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

        private void TbctrlCus_TabIndexChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TbctrlCus_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid();
        }
    }
}
