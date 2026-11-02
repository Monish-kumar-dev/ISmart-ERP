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
    public partial class FrmAreaMaster : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        public FrmAreaMaster()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmUOM_Load(object sender, EventArgs e)
        {
            try
            {
                Chkstatus.Visible = false;

                SW.SWFormColor(this);
                SW.SWGridColor(GrdArea);
                SW.SWRowHeaderNo(GrdArea);
                SW.SetFunctionalrights("Warehouse", "Area");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtAreaName.Focus();
                FillGrid();
                AutoCompelete();
                Codegen();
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
            dt = BL.SelectAreaMaster("", "AutoCompUomName");
            SW.SWSetAutoCompleteTextBox(TxtAreaName,dt);
        }

        public void Codegen()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectAreaMaster("", "MaxIncNo");

            if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
            {
                int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                TxtAreaCode.Text =  "ARA" + "0000001";//+ Convert.ToString(String.Format("{0:D2}",incno));
            }
            else
            {
                int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                TxtAreaCode.Text = "ARA" + Convert.ToString(String.Format("{0:D7}", incno + 1));
            }
        }


        private void TxtUOMCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtAreaCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_AreaMaster", "AreaCode", TxtAreaCode.Text) == false)
                        {
                            TxtAreaCode.Text = "";
                            TxtAreaCode.Focus();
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
                if (TxtAreaName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_AreaMaster", "AreaName", TxtAreaName.Text) == false)
                        {
                            TxtAreaName.Text = "";
                            TxtAreaName.Focus();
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
                if (TxtAreaCode.Text == "")
                {
                    MessageBox.Show("Area Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtAreaCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            Codegen();
                            Chkstatus.Visible = false;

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
                InsertUOM(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertUOM(StrFlagtype);
            }
        }

        private void InsertUOM(String Type)
        {
            string status;
            if (Chkstatus.Checked == true)
            {
                 status = "1";
            }
            else
            {
                 status = "0";

            }

            string incNo=TxtAreaCode.Text.Substring(3,7);
            int inc = Convert.ToInt32(incNo);
            dt = BL.AreaMaster(TxtAreaCode.Text, TxtAreaName.Text, TxtDistrict.Text, TxtState.Text,TxtCountry.Text, status,
                inc, SWOT_MFG.MdlAuto.StrUserName, 
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type);   

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Warehouse", "Area");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtAreaName.Focus();
                FillGrid();
                AutoCompelete();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            dt.Rows.Clear();
            //GrdArea.Rows.Clear();
            dt = BL.SelectAreaMaster("", "FillGrid");
            GrdArea.DataSource = dt;
            //if (dt.Rows.Count>0)
            //{
            //    for(int i=0;i<dt.Rows.Count;i++)
            //    {
            //        GrdArea.Rows.Add();
            //        GrdArea.Rows[i].Cells[0].Value = dt.Rows[i]["AreaCode"].ToString();
            //        GrdArea.Rows[i].Cells[1].Value = dt.Rows[i]["AreaName"].ToString();                  
            //    }
            //}
        }

        private void GrdUOM_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdArea.CurrentRow.Cells[0].Value) != "")
                {
                   // FrmUOM_Activated("", e);
                    
                    if (GrdArea.CurrentCell.ColumnIndex == 0)
                    {
                        SW.SetFunctionalrights("Warehouse", "Area");
                        Chkstatus.Visible = true;
                        StrAction = "Update";
                        TxtAreaCode.Text = Convert.ToString(GrdArea.CurrentRow.Cells["Column1"].Value);
                        TxtAreaName.Text = Convert.ToString(GrdArea.CurrentRow.Cells["Column2"].Value);

                        dt = BL.SelectAreaMaster(Convert.ToString(GrdArea.CurrentRow.Cells["Column1"].Value),"Select");
                        if (dt.Rows.Count > 0)
                        {
                            TxtDistrict.Text = dt.Rows[0]["District"].ToString();
                            TxtState.Text = dt.Rows[0]["State"].ToString();
                            TxtCountry.Text = dt.Rows[0]["Country"].ToString();
                            if (Convert.ToInt32(dt.Rows[0]["Status"]) == 1)
                            {
                                Chkstatus.Checked = true;
                            }
                            else
                            {
                                Chkstatus.Checked = false;
                            }
                        }

                        SW.SWFormButtonStatus(this, "Update");
                        TxtAreaName.Focus();                       
                    }

                    else if (GrdArea.CurrentCell.ColumnIndex == 1)
                    {
                       // FrmUOM_Activated("", e);
                        SW.SetFunctionalrights("Warehouse", "Area");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectAreaMaster(Convert.ToString(GrdArea.CurrentRow.Cells["Column1"].Value),"Delete");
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
                            FillGrid();
                            AutoCompelete();
                            Codegen();
                            Chkstatus.Visible = false;
                            StrAction = "Save";
                            BtnSubmit.Text = "&Submit";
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
                SW.SWRowHeaderNo(GrdArea);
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
                SW.SWRowHeaderNo(GrdArea);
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
                Callsearch("AreaMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AreaMaster");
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
                case "AreaMaster":
                    SW.SWComSearch("select distinct areaCode,areaName from Tbl_AreaMaster", "AreaMaster", "areaCode", "areaName", this, "", "Area Code", "Area Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Districts":
                    SW.SWComSearch("select distinct District,State,Country from Tbl_AreaMaster", "Districts", "District", "State", this, "", "District", "State", "Asc", "Country", "Country", "", "", "", "", "", "", "", "", "", 0, "");
                    break; 
                    
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "AreaMaster":
                    TxtSAreaCode.Text = FrmView.listvar;
                    break;       
            }

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Districts":
                    TxtDistrict.Text = FrmView.listvar;
                    TxtState.Text = FrmView.ListSubVar;
                    TxtCountry.Text = FrmView.ListSubVar1;
                    break;
            }
        }

        private void TxtSUOMCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdArea.Rows.Clear();
                if (TxtSAreaCode.Text != "")
                {
                    dt = BL.SelectAreaMaster(TxtSAreaCode.Text, "TextChanged");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdArea.Rows.Add();
                            GrdArea.Rows[i].Cells[0].Value = dt.Rows[i]["AreaCode"].ToString();
                            GrdArea.Rows[i].Cells[1].Value = dt.Rows[i]["AreaName"].ToString();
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
                        Callsearch("AreaMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AreaMaster");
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
                    Callsearch("AreaMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AreaMaster");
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
                    SW.SetFunctionalrights("Warehouse", "Area");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);                 
                    StrAction = "Save";
                    TxtAreaName.Focus();
                    AutoCompelete();
                    Codegen();
                    FillGrid();
                    Chkstatus.Visible = false;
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
                TxtSAreaCode.Clear();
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

        private void TxtUOMCode_KeyPress(object sender, KeyPressEventArgs e)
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
                SW.SetFunctionalrights("Warehouse", "Area");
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

        private void FrmUOM_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "AreaMaster", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "AreaMaster", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtDistrict_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (ChkNew.Checked == false)
                {
                    Callsearch("Districts");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AreaMaster");
                    FrmV.ShowDialog(this);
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

        private void TxtDistrict_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (ChkNew.Checked == false)
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Districts");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AreaMaster");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDistrict_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (ChkNew.Checked == false)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Districts");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AreaMaster");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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
    }
}
