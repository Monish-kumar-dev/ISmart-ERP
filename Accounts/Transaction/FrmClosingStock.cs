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
    public partial class FrmClosingStock : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;

        public FrmClosingStock()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMaster_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLocation);
                SW.SWRowHeaderNo(GrdLocation);
                SW.SetFunctionalrights("Accounts", "Closing Stock Updation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
              //  AutoComplete();
                TxtLocationCode.Focus();
              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtClosingStockDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_ClosingStock", "IncNo", "", "AccYear", MdlAuto.StrAccYear, "");
            TxtSINo.Text = Convert.ToString(String.Format("{0:D5}", IncNo));
            TxtAccYear.Text = MdlAuto.StrAccYear;
            TxtDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Account":
                        SW.SWComSearch("select distinct AccCode,AccName,AccHead from Tbl_Account", "Account", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "AccHead", "AccHead", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location1":
                        SW.SWComSearch("select distinct LocationCode,LocationName,StateName from Tbl_Location", "Location1", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "Account":
                        TxtAccountCode.Text = FrmView.listvar;
                        TxtAccountName.Text = FrmView.ListSubVar;
                        break;
                    case "Location1":
                        TxtLocationSearch.Text = FrmView.listvar;
                        
                        break;
                  
                }
            }
            catch (Exception ex)
            {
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

                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdLocation))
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
                InsertTable(StrFlagtype);

            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);

            }
        }

        private void InsertTable(string Type)
        {
           
            DataTable Dt = new DataTable();
            string com = TxtSINo.Text + "/" + TxtAccYear.Text;
            Dt = BL.ClosingStock(com.ToString(), TxtSINo.Text, TxtAccYear.Text, TxtDate.Text, TxtLocationCode.Text, TxtLocationName.Text, TxtAccountCode.Text, TxtAccountName.Text, TxtClosingStockDate.Text,
                TxtClosingStockValue.Text,Type);              

            ErrorResult = BL.checkErrorinDatatable(Dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + Dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdLocation.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "Closing Stock Updation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");     
                FillGrid();

                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
     
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdLocation.Rows.Clear();
            DataTable ds = new DataTable();
            //ds.Tables.Clear();
            ds = BL.ClosingStockSelect("", "Select");        
            int row = ds.Rows.Count;
            if (row > 0)
            {
                GrdLocation.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdLocation.Rows.Add();
                    GrdLocation.Rows[i].Cells[0].Value = ds.Rows[i]["SINO"].ToString();
                    GrdLocation.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Rows[i]["Date"]).ToString("dd/MM/yyyy");
                    GrdLocation.Rows[i].Cells[2].Value = ds.Rows[i]["LocationCode"].ToString();
                    GrdLocation.Rows[i].Cells[3].Value = ds.Rows[i]["LocationName"].ToString();
                    GrdLocation.Rows[i].Cells[4].Value = ds.Rows[i]["AccountCode"].ToString();
                    GrdLocation.Rows[i].Cells[5].Value = ds.Rows[i]["AccountName"].ToString();


                }
            }
        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ClosingStock");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHelp1.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ClosingStock");
                        FrmV.Show(this);
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ClosingStock");
                        FrmV.Show(this);
                        e.Handled = true;
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ClosingStock");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHelp2.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ClosingStock");
                        FrmV.Show(this);
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ClosingStock");
                        FrmV.Show(this);
                        e.Handled = true;
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationSearch_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ClosingStock");
                    FrmV.Show(this);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationSearch_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblSHelp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationSearch_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationSearch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ClosingStock");
                        FrmV.Show(this);
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationSearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ClosingStock");
                        FrmV.Show(this);
                        e.Handled = true;
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            try
            {
                SW.SetFunctionalrights("Accounts", "Closing Stock Updation");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);

                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    StrAction = "Save";                   
                    FillGrid();                 
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtLocationSearch.Clear();
                FillGrid();
                CodeGen();
                TxtLocationSearch.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLocation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdLocation.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdLocation.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Accounts", "Closing Stock Updation");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdLocation.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtSINo.Text = sps[0];
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdLocation.CurrentRow.Cells[0].Value));
                        tabControl1.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdLocation.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Accounts", "Closing Stock Updation");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                       
                               if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult = "";
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.ClosingStockSelect(Convert.ToString(GrdLocation.CurrentRow.Cells[0].Value), "Delete");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        FillGrid();
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    
                                    GrdLocation.Rows.Clear();
                                    SW.SWCntrlsClear(this);

                                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                    CodeGen();
                                    SW.SetFunctionalrights("Accounts", "Closing Stock Updation");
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdLocation.Rows.Clear();
                    StrAction = "Save";
                    FillGrid();
                    SW.SetFunctionalrights("Accounts", "Closing Stock Updation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                 
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        CodeGen();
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

        public void DisplayHeaderTable(String SINO)
        {
            try
            {
                
                DataSet DS = new DataSet();
                SqlConnection con = SW.SwotConnection();
                SqlDataAdapter SDA = new SqlDataAdapter("select * from Tbl_ClosingStock where SINO='"+SINO+"'", con);
                SDA.Fill(DS, "Tbl_ClosingStock");
                GrdLocation.Rows.Clear();
                if (DS.Tables[0].Rows.Count > 0)
                {

                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = DS.Tables[0].Rows[0]["LocationName"].ToString();
                    TxtAccountCode.Text = DS.Tables[0].Rows[0]["AccountCode"].ToString();
                    TxtAccountName.Text = DS.Tables[0].Rows[0]["AccountName"].ToString();
                    TxtDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationSearch_TextChanged(object sender, EventArgs e)
        {
            if (TxtLocationSearch.Text != "")
            {
                SqlConnection con = SW.SwotConnection();
                DataSet ds = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select * from Tbl_ClosingStock where LocationCode='" + TxtLocationSearch.Text + "'", con);
                SDA.Fill(ds, "Tbl_ClosingStock");
                GrdLocation.Rows.Clear();
                int row = ds.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdLocation.Rows.Add();
                        GrdLocation.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["SINO"].ToString();
                        GrdLocation.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["Date"]).ToString("dd/MM/yyyy");
                        GrdLocation.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["LocationCode"].ToString();
                        GrdLocation.Rows[i].Cells[3].Value = ds.Tables[0].Rows[i]["LocationName"].ToString();
                        GrdLocation.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["AccountCode"].ToString();
                        GrdLocation.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["AccountName"].ToString();


                    }
                }
            }
        }

        private void TxtClosingStockValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtClosingStockValue.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(tabControl1, e);
            base.OnKeyDown(e);
       }

        private void FrmClosingStock_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmClosingStock_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
             //   SW.SetFunctionalrights("Accounts", "Payroll System JV");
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

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtDate);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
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
