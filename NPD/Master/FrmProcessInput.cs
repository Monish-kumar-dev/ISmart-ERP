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
    public partial class FrmProcessInput : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable DtData = new DataTable();
        int _intIncNo;
        DataTable dt = new DataTable();

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        public FrmProcessInput()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmProcessInput_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdProcessInput);
                SW.SWRowHeaderNo(GrdProcessInput);
                SW.SWGridColor(GrdSProcessInput);
                SW.SWRowHeaderNo(GrdSProcessInput);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                FillGrid();
                //CodeGen();
                TxtLocationCode.Focus();
             
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmProcessInput_FormClosing(object sender, FormClosingEventArgs e)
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
                //e.Cancel = true;
                // BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
                SW.SetFunctionalrights("TS", "Process Input");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {

        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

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
                    GrdProcessInput.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    //AutoGen();
                    TxtLocationCode.Focus();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtPartNo_Enter(object sender, EventArgs e)
        {

        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtPartNo_Leave(object sender, EventArgs e)
        {

        }

        private void TxtVendorcode_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtVendorcode_Enter(object sender, EventArgs e)
        {

        }

        private void TxtVendorcode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtVendorcode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtVendorcode_Leave(object sender, EventArgs e)
        {

        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_ProcessInputHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear,TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;
            //DRow["EntryNo"] = Convert.ToString(TxtEntryNo.Text);
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("FailureDetails", typeof(string)));
            DtData.Columns.Add(new DataColumn("PossibleReason", typeof(string)));
            DtData.Columns.Add(new DataColumn("CounterMeasure", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdProcessInput.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["FailureDetails"] = Convert.ToString(GrdProcessInput.Rows[i].Cells[0].Value);
                DRow["PossibleReason"] = Convert.ToString(GrdProcessInput.Rows[i].Cells[1].Value);
                DRow["CounterMeasure"] = Convert.ToString(GrdProcessInput.Rows[i].Cells[2].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.ProcessInput(com.ToString(), TxtAccYear.Text, TxtEntryDate.Text, TxtCustName.Text, TxtPartNo.Text,TxtLocationCode.Text, CmbMoldToolDraw.Text,
                       CmbMoldToolDevelop.Text, CmbAnySimilarPart.Text, TxtSpecify1.Text, TxtSpecify2.Text, TxtSpecify3.Text, TxtCustWarrenty.Text, TxtWarrantyCost.Text, TxtCustComplaints1.Text,
                       TxtCustComplants2.Text, TxtInternalRejection.Text, TxtProcessCapability.Text, FlagType, DtAllocate,Convert.ToInt16(TxtEntryNo.Text));

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdProcessInput.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid()
        {
            GrdSProcessInput.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectProcessInput("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSProcessInput.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSProcessInput.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSProcessInput.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();


                }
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
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdProcessInput))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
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
                TxtSEntryNo.Clear();
                FillGrid();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSProcessInput_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSProcessInput.CurrentCell.ColumnIndex == 3)
                    {
                        FrmProcessInput_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 5, 5);
                        //TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value));
                        TblCtrlAPQPProcessInput.SelectedTab = Add;

                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSProcessInput.CurrentCell.ColumnIndex == 4)
                    {
                        //FrmProcessInput_Activated("", e);
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allow", CompanyName);
                        //    return;
                        //}

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeleteProcessInput(Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSEntryNo.Clear();
                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectProcessInput(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDate"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                }
              //  TxtEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                CmbMoldToolDraw.Text = DS.Tables[0].Rows[0]["MoldToolDrawing"].ToString();
                CmbMoldToolDevelop.Text= DS.Tables[0].Rows[0]["MoldToolDevelop"].ToString();
                CmbAnySimilarPart.Text=DS.Tables[0].Rows[0]["AnySimilar"].ToString();
                TxtSpecify1.Text=DS.Tables[0].Rows[0]["Specify1"].ToString();
                TxtSpecify2.Text=DS.Tables[0].Rows[0]["Specify2"].ToString();
                TxtSpecify3.Text=DS.Tables[0].Rows[0]["Specify3"].ToString();
                TxtCustWarrenty.Text=DS.Tables[0].Rows[0]["CustWarrenty"].ToString();
                TxtWarrantyCost.Text=DS.Tables[0].Rows[0]["WarrentyCost"].ToString();
                TxtCustComplaints1.Text=DS.Tables[0].Rows[0]["CustComplaints1"].ToString();
                TxtCustComplants2.Text=DS.Tables[0].Rows[0]["CustComplaints2"].ToString();
                TxtInternalRejection.Text=DS.Tables[0].Rows[0]["InternalRejection"].ToString();
                TxtProcessCapability.Text=DS.Tables[0].Rows[0]["ProcessCapality"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtEntryNo.Enabled = false;
            }
        }

        public void DisplayDtTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectProcessInput(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdProcessInput.Rows.Add();
                    GrdProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["FailureDetails"].ToString();
                    GrdProcessInput.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["PossibleReason"].ToString();
                    GrdProcessInput.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CounterMeasure"].ToString();

                }
            }
        }
        private void FrmProcessInput_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //    Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Input", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Input", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdSProcessInput.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.SelectProcessInput(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSProcessInput.Rows.Add();
                            GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdSProcessInput.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdSProcessInput.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbMoldToolDraw_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMoldToolDevelop_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbAnySimilarPart_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

         public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":

                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Part":
                        SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_ItemHd ", "Part", "ItemCode", "ItemName", this, "", "Part No", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                      
                   case "Entry":
                        SW.SWComSearch("select distinct Entryno,PartNo,CustomerName from Tbl_ProcessInputHd ", "Entry", "Entryno", "PartNo", this, "", "Entry No", "Part No", "Asc", "CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;  
                
                   case "Customer":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_CustomerHt ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break; 
                   }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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

                    case "Entry":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        break;
                    case "Customer":
                        TxtCustName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                label1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            try
            {
                label1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick_1(object sender, EventArgs e)
        {
     
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                        FrmV.Show(this);
                    }
               // }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Enter_1(object sender, EventArgs e)
        {
            label25.Visible = true;
        }

        private void TxtPartNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Part");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
             //   }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            

        }

        private void TxtPartNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
           
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Leave_1(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void TxtCustName_DoubleClick(object sender, EventArgs e)
        {
            
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                        FrmV.Show(this);
                    }
              //  }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_Enter(object sender, EventArgs e)
        {
            label26.Visible = true;
        }

        private void TxtCustName_KeyDown(object sender, KeyEventArgs e)
        {
         
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
            //    }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_KeyPress(object sender, KeyPressEventArgs e)
        {
            
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_Leave(object sender, EventArgs e)
        {
            label26.Visible = false;
        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lblhelp2.Visible = true;
            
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
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                        FrmV.ShowDialog(this);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProcessInput");
                        FrmV.ShowDialog(this);
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdProcessInput.Rows.Clear();
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    FillGrid();
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmProcessInput_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSProcessInput_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSProcessInput);
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblhelp2.Visible = false;
        }

        private void GrdProcessInput_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdProcessInput);
        }

        private void GrdSProcessInput_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdSProcessInput);
        }

        private void GrdProcessInput_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSProcessInput);
        }

    }
}

