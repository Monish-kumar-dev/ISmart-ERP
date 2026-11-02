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
    public partial class FrmLocation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, ShortName,  TmpInc;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;

        public FrmLocation()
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

        private void AutoLocationCode()
        {
            //if (StrAction == "Save")
            //{
            //    if (TxtCostCategory.Text != "")
            //    {
            //        string str1;
            //        string TmpStr;
            //        con = SW.SwotConnection();
            //        con.Open();
            //        str1 = "select MAX(IncNo) INCNO from Tbl_Location where ShortName='" + ShortName + "'";
            //        cmd = new SqlCommand(str1, con);
            //        SqlDataReader dr = cmd.ExecuteReader();
            //        while (dr.Read())
            //        {
            //            TmpStr = dr["IncNo"].ToString();
            //            if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
            //            {
            //                TmpInc = "001";
            //                String OperationCode = ShortName + "-C" + TmpInc;
            //                TxtLocationCode.Text = OperationCode.ToString();
            //            }
            //            else
            //            {
            //                TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
            //                String OperationCode = ShortName + "-C" + TmpInc.ToString();
            //                TxtLocationCode.Text = OperationCode.ToString();
            //            }
            //        }
            //        SW.SwotConnection().Close();
            //    }
            //}

        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                //**//  
                case "Location":
                    SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "CostCategory":
                    SW.SWComSearch("select distinct CostCategoryCode,CostCategoryName from Tbl_CostCategory", "CostCategory", "CostCategoryCode", "CostCategoryName", this, "", "Cost Category Code", "Cost Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "State":
                    SW.SWComSearch("select distinct StateCode,StateName from Tbl_State", "State", "StateCode", "StateName", this, "", "State Code", "State Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Price":
                    SW.SWComSearch("select distinct PanelType,PanelNo,LocationCode from Tbl_PanelPriceHd", "Price", "PanelType", "PanelNo", this, "", "Panel Type", "Panel No", "Asc", "LocationCode", "Location Code", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtSLocationCode.Text = FrmView.listvar;
                    break;
                case "CostCategory":
                    TxtCostCateCode.Text = FrmView.listvar;
                    TxtCostCategory.Text = FrmView.ListSubVar;
                    ShortName = SW.SWGet_Name("ShortName", "Tbl_CostCategory", "CostCategoryCode", FrmView.listvar);
                    AutoLocationCode();
                    break;
                case "State":
                    txtStateCode.Text = FrmView.listvar;
                    txtStateName.Text = FrmView.ListSubVar;
                    break;

                case "Price":
                    txtPricePanelNo.Text = FrmView.ListSubVar;

                    break;

            }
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
            dt.Rows.Clear();

            dt = BL.Location(ShortName, TxtCostCateCode.Text, TxtLocationCode.Text, TxtLocationName.Text, TmpInc, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, txtStateCode.Text, TxtShortName.Text,txtStateName.Text,TxtOffAdd.Text,
            TxtOffAdd1.Text,TxtCity.Text,TxtCountry.Text,TxtPincode.Text,TxtOffph.Text,TxtMail.Text,txtMobileNo.Text,
            TxtContactPerson.Text, TxtPersonMobileNo.Text, CmbLocationtype.Text,TxtTinNo.Text,TxtPanNo.Text,TxtEccNo.Text,TxtSerTaxNo.Text,TxtCstNo.Text,
            TxtRange.Text, TxtDivision.Text, TxtComition.Text, TxtRangeAdd.Text, TxtPlaNo.Text, TxtBranchName.Text, txtPricePanelNo.Text, TxtCINNO.Text, CmbGst.Text, txtGst.Text, txtArn.Text,
            TxtLOA.Text,TxtEPF.Text,TxtESI.Text,TxtFactoryRegNo.Text,TxtIEC.Text,TxtTAN.Text,TXTLegalName.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                CmbGst.SelectedIndex = -1;
                txtGst.Clear();
                txtArn.Clear();            
                SW.SetFunctionalrights("Accounts", "Location");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                // AutoCostCenterCode();
                TxtCostCategory.Focus();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectLocation("", "LocationAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtLocationName, DtSelect);
                DtSelect = BL.SelectLocation("", "ShortNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtShortName, DtSelect);
                //*****//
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
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                }
                if (txtStateName.Text == "")
                {
                    MessageBox.Show("State Name should not be Empty");
                    //tabControl1.SelectedTab = General;
                    txtStateName.Focus();

                    return;

                }
                else if (CmbGst.Text == "")
                {
                    MessageBox.Show("GST Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmbGst.Focus();
                    return;

                }
                else if (txtGst.Text == "" && txtArn.Text == "Register")
                {
                    MessageBox.Show("GST IN No or ARN No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtGst.Focus();
                    return;
                }
                //else if (txtArn.Text == "" && CmbGst.Text == "Register")
                //{
                //    MessageBox.Show("ARN No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    txtArn.Focus();
                //    return;
                //}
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
                    SW.SetFunctionalrights("Accounts", "Location");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    CmbGst.SelectedIndex = -1;
                    txtGst.Clear();
                    txtArn.Clear();
                    StrAction = "Save";
                    FillGrid();
                    //AutoCostCenterCode();
                    TxtCostCategory.Focus();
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
                TxtSLocationCode.Clear();
                FillGrid1();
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
           // GrdLocation.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectLocation("", "FillGrid");
            if (selectDtData.Rows.Count > 0)
            {
                GrdLocation.AutoGenerateColumns = false;
                GrdLocation.DataSource = selectDtData;
                SW.SWRowHeaderNo(GrdLocation);
            }
            else
            {
                GrdLocation.AutoGenerateColumns = false;
                GrdLocation.DataSource = selectDtData;
                GrdLocation.Refresh();
            }

                //for (int i = 0; i < selectDtData.Rows.Count; i++)
                //{
                //    GrdLocation.Rows.Add();
                //    GrdLocation.Rows[i].Cells[0].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                //    GrdLocation.Rows[i].Cells[1].Value = selectDtData.Rows[i]["LocationName"].ToString();
                //}
            
        }

        private void FillGrid1()
        {
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectLocation("", "ShowAll");
            if (selectDtData.Rows.Count > 0)
            {
                GrdLocation.AutoGenerateColumns = false;
                GrdLocation.DataSource = selectDtData;
                SW.SWRowHeaderNo(GrdLocation);
            }
            else
            {
                GrdLocation.AutoGenerateColumns = false;
                GrdLocation.DataSource = selectDtData;
                GrdLocation.Refresh();
            }
        }


        private void FrmLocation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Location", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Location", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void FrmLocation_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Location");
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

        private void FrmLocation_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmLocation_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdLocation);
                SW.SWRowHeaderNo(GrdLocation);
                SW.SetFunctionalrights("Accounts", "Location");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               // FillGrid();
                TxtCostCategory.Focus();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectLocation("", "LocationAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtLocationName, DtSelect);
                DtSelect = BL.SelectLocation("", "ShortNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtShortName, DtSelect);
                //*****//
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLocation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdLocation.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdLocation.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Accounts", "Location");
                        //FrmLocation_Activated("", e);
                        StrAction = "Update";
                        TxtLocationCode.Text = Convert.ToString(GrdLocation.CurrentRow.Cells[0].Value);
                        TxtLocationName.Text = Convert.ToString(GrdLocation.CurrentRow.Cells[1].Value);
                        DataTable SelectData = new DataTable();
                        SelectData = BL.SelectLocation(Convert.ToString(GrdLocation.CurrentRow.Cells[0].Value), "Select");
                        TxtCostCateCode.Text = SelectData.Rows[0]["CostCategory"].ToString();
                        TxtCostCategory.Text = SW.SWGet_Name("CostCategoryName", "Tbl_CostCategory", "CostCategoryCode", TxtCostCateCode.Text);
                        ShortName = SelectData.Rows[0]["ShortName"].ToString();
                        txtStateCode.Text = SelectData.Rows[0]["StateCode"].ToString();
                        txtStateName.Text = SelectData.Rows[0]["StateName"].ToString();
                        TxtShortName.Text = SelectData.Rows[0]["LocationShortName"].ToString();
                        TxtOffAdd.Text = SelectData.Rows[0]["OfficeAddress1"].ToString();
                        TxtOffAdd1.Text = SelectData.Rows[0]["OfficeAddress2"].ToString();
                        TxtCity.Text = SelectData.Rows[0]["City"].ToString();
                        TxtCountry.Text = SelectData.Rows[0]["Country"].ToString();
                        TxtPincode.Text = SelectData.Rows[0]["PinCode"].ToString();
                        TxtOffph.Text = SelectData.Rows[0]["OfficePhone"].ToString();
                        TxtMail.Text = SelectData.Rows[0]["OfficeMailId"].ToString();
                        txtMobileNo.Text = SelectData.Rows[0]["MobileNo"].ToString();
                        TxtPersonMobileNo.Text = SelectData.Rows[0]["PersonMobileNo"].ToString();
                        TxtContactPerson.Text = SelectData.Rows[0]["ContactPerson"].ToString();
                        CmbLocationtype.Text = SelectData.Rows[0]["LocationType"].ToString();
                        TxtTinNo.Text = SelectData.Rows[0]["TINNo"].ToString();
                        TxtPanNo.Text = SelectData.Rows[0]["PANNo"].ToString();
                        TxtEccNo.Text = SelectData.Rows[0]["ECCNo"].ToString();
                        TxtSerTaxNo.Text = SelectData.Rows[0]["ServisTaxNo"].ToString();
                        TxtCstNo.Text = SelectData.Rows[0]["CSTNo"].ToString();
                        TxtRange.Text = SelectData.Rows[0]["Range"].ToString();
                        TxtDivision.Text = SelectData.Rows[0]["Division"].ToString();
                        TxtComition.Text = SelectData.Rows[0]["ComitionRate"].ToString();
                        TxtRangeAdd.Text = SelectData.Rows[0]["RangeAddress"].ToString();
                        TxtPlaNo.Text = SelectData.Rows[0]["PLANo"].ToString();
                        TxtBranchName.Text = SelectData.Rows[0]["BranchName"].ToString();
                        txtPricePanelNo.Text = SelectData.Rows[0]["PricePanelNo"].ToString();
                        CmbGst.Text = SelectData.Rows[0]["GstInType"].ToString();
                        txtArn.Text = SelectData.Rows[0]["ArnNo"].ToString();
                        txtGst.Text = SelectData.Rows[0]["GstInNo"].ToString();
                        TxtCINNO.Text = SelectData.Rows[0]["CINNO"].ToString();
                        TxtLOA.Text = SelectData.Rows[0]["LOANO"].ToString();
                        TxtEPF.Text = SelectData.Rows[0]["EPFNo"].ToString();
                        TxtESI.Text = SelectData.Rows[0]["ESINo"].ToString();
                        TxtFactoryRegNo.Text = SelectData.Rows[0]["FactoryRegNo"].ToString();
                        TxtIEC.Text = SelectData.Rows[0]["IECNo"].ToString();
                        TxtTAN.Text = SelectData.Rows[0]["TANNo"].ToString();
                        TXTLegalName.Text = SelectData.Rows[0]["LegalName"].ToString(); 
                        tabControl1.SelectedTab = Add;

                        TxtLocationCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdLocation.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Accounts", "Location");
                        //FrmLocation_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }

                        if (SW.ChkReverseData("This Location", "Tbl_InvoiceHd", "LocationCode", Convert.ToString(GrdLocation.CurrentRow.Cells[0].Value), "", "", "Invoice"))
                        {
                            if (SW.ChkReverseData("This Location", "Tbl_SupGrnHd", "LocationCode", Convert.ToString(GrdLocation.CurrentRow.Cells[0].Value), "", "", "Supplier Grn"))
                            {

                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectLocation(Convert.ToString(GrdLocation.CurrentRow.Cells[0].Value), "Delete");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                        //***Auto Complete
                                        DataTable DtSelect = new DataTable();
                                        DtSelect = BL.SelectLocation("", "LocationAutoComplete");
                                        SW.SWSetAutoCompleteTextBox(TxtLocationName, DtSelect);
                                        DtSelect = BL.SelectLocation("", "ShortNameAutoComplete");
                                        SW.SWSetAutoCompleteTextBox(TxtShortName, DtSelect);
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

        private void GrdLocation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLocation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLocation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdLocation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void txtStateName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("State");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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

        private void txtStateName_Enter(object sender, EventArgs e)
        {
            try
            {
                lblh.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtStateName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("State");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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

        private void txtStateName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("State");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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

        private void txtStateName_Leave(object sender, EventArgs e)
        {
            lblh.Visible = false;
        }

        private void TxtLocationCategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("CostCategory");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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

        private void TxtLocationCategory_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtCostCategory, LblF1, 0);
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

        private void TxtLocationCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("CostCategory");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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

        private void TxtLocationCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("CostCategory");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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

        private void TxtLocationCategory_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                AutoLocationCode();
                LblF1.Visible = false;
            }
        }

        private void TxtLocationCategory_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                AutoLocationCode();
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            //e.Handled = true;
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
          //  e.Handled = true;
        }

        private void TxtLocationCode_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                //    if (StrAction == "Save")
                //    {
                //        if (SW.ChkRepeatData("Tbl_Location", "LocationCode", TxtLocationCode.Text) == false)
                //        {
                //            TxtLocationCode.Text = "";
                //            TxtLocationCode.Focus();
                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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

        private void TxtSLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocationCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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

        private void TxtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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

        private void TxtSLocationCode_Leave(object sender, EventArgs e)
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

        private void TxtSLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text != "")
                {
                    //GrdLocation.Rows.Clear();
                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.SelectLocation(TxtSLocationCode.Text, "Select");
                    if (selectDtData.Rows.Count > 0)
                    {
                        GrdLocation.AutoGenerateColumns = false;
                        GrdLocation.DataSource = selectDtData;
                        SW.SWRowHeaderNo(GrdLocation);

                        //for (int i = 0; i < selectDtData.Rows.Count; i++)
                        //{
                        //    GrdLocation.Rows.Add();
                        //    GrdLocation.Rows[i].Cells[0].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                        //    GrdLocation.Rows[i].Cells[1].Value = selectDtData.Rows[i]["LocationName"].ToString();
                        //}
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

        private void TxtShortName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void TxtShortName_TextChanged(object sender, EventArgs e)
        {
            TxtShortName.Text.ToUpper();
        }

        private void TxtShortName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtShortName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_Location", "LocationShortName", TxtShortName.Text) == false)
                        {
                            TxtShortName.Text = "";
                            TxtShortName.Focus();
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
                        SW.SetFunctionalrights("Accounts", "Location");
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                        AutoLocationCode();
                    }
                }
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    AutoLocationCode();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SetFunctionalrights("Accounts", "Location");
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        AutoLocationCode();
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

        private void TxtMail_Validated(object sender, EventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" +
                         @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" +
                         @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                if (TxtMail.Text.Length > 0)
                {
                    if (_EMail.IsMatch(TxtMail.Text))
                    {

                    }
                    else
                    {
                        MessageBox.Show("Enter Valid E-mail ID");
                        TxtMail.Clear();
                        TxtMail.Focus();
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

        private void TxtOffph_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                string txtValue = "[0123456789-,/\\ +]";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else if ((int)e.KeyChar == 8 || (int)e.KeyChar == 13)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Allow Only [0-9-,/\\ ]", SW.strCompanyName);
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

        private void txtMobileNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                string txtValue = "[0123456789-,/\\ +]";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else if ((int)e.KeyChar == 8 || (int)e.KeyChar == 13)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Allow Only [0-9-,/\\ ]", SW.strCompanyName);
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

        private void TxtPincode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtPincode.Text, e);
                int ascii = Convert.ToInt16(e.KeyChar);
                if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
                {
                    e.Handled = false;
                }
                else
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

        private void txtPricePanelNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Price");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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

        private void txtPricePanelNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Price");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPricePanelNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Price");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Location");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbLocationtype_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbGst_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbGst.Text == "Register")
            {
                Labgst.Visible = true;
                txtGst.Visible = true;
                label14.Visible = true;
                Labarn.Visible = true;
                txtArn.Visible = true;
                label29.Visible = true;
            }
            else
            {
                txtGst.Clear();
                txtArn.Clear();
                Labgst.Visible = false;
                txtGst.Visible = false;
                label14.Visible = false;
                Labarn.Visible = false;
                txtArn.Visible = false;
                label29.Visible = false;
            }
        }

        private void txtGst_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

      
    }
}
