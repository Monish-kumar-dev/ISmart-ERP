using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmDistributor : Form
    {
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;
        SqlConnection con;
        SqlCommand cmd;
       
        DataTable dt = new DataTable();
        int Count = 0;

        public FrmDistributor()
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

        private void FrmDistributor_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSupp);
                SW.SWRowHeaderNo(GrdSupp);
                SW.SWGridColor(GridSupplier);
                SW.SWRowHeaderNo(GridSupplier);
                StrAction = "Save";
                AutoSupplierCode();
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectDistributorMaster("", "DistributorNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtPartyName, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "OffAddrAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtOffAdd, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "OffAddr1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtOffAdd1, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "CityAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtCity, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "StateAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtState, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "CountryAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtCountry, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "StateAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtState, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "EmailAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtMail, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "PinCodeAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtPincode, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "offPhAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtOffph, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "MobileAutoComplete");
                //SW.SWSetAutoCompleteTextBox(txtMobileNo, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "FaxAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtFax, DtSelect);

                //DtSelect = BL.SelectEmployeeMaster("", "", "FacAddrAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtFacAdd, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "FacAddr1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtFacAdd1, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "City1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtCity1, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "State1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtState1, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "Country1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtCountry1, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "State1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtState1, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "Email1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtEmail, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "PinCode1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtPincode1, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "offPh1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtFacPh, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "Mobile1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(txtMobileNo1, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "Fax1AutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtFax1, DtSelect);
                ////*********Bank Details**********//
                //DtSelect = BL.SelectEmployeeMaster("", "", "BankNameAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtBankName, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "AccNoAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtAccNo, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "BranchAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtBranchBank, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "BankCityAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtCityBank, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "MICRAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtMICRNo, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "IFSCAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtIFSC, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "BenificiaryAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtBeneficiary, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "PanNoAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtPanNo, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "CreditAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtCreditli, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "CreditDayAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtBeneficiary, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "PriceMonthAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtPriceMonths, DtSelect);

                ////****************Tax Details*******************//
                //DtSelect = BL.SelectEmployeeMaster("", "", "SerTaxAutoComplete");
                //SW.SWSetAutoCompleteTextBox(txtSerTaxNo, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "CstNoAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtCstno, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "TinNoAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtTinno, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "TaxNoAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtTaxno, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "PanNoAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtPan, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "EccNoAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtEccno, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "ExcRangeAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtRange, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "DivisionAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtDivision, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "AreaCodeAutoComplete");
                //SW.SWSetAutoCompleteTextBox(txtAreaCode, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "CollectrateAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtCollectorate, DtSelect);
                //DtSelect = BL.SelectEmployeeMaster("", "", "DistributorCodeAutoComplete");
                //SW.SWSetAutoCompleteTextBox(TxtDistributor, DtSelect);
                //*****//
                //AutoGen();
                FillGrid();
                TxtPartyName.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDistributor_KeyPress(object sender, KeyPressEventArgs e)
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Distributor":
                    SW.SWComSearch("select distinct DistributorCode,DistributorName from Tbl_DistributorHd", "Distributor", "DistributorCode", "DistributorName", this, "", "Distributor Code", "Distributor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Distributor":
                    TxtSPartyCode.Text = FrmView.listvar;
                    break;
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

        private void AutoGen()
        {
            TxtCity.Text = "CHENNAI";
            TxtCity1.Text = "CHENNAI";
            TxtState.Text = "TAMILNADU";
            TxtState1.Text = "TAMILNADU";
            TxtCountry.Text = "INDIA";
            TxtCountry1.Text = "INDIA";
        }
             
        private void InsertTable(string FlagType)
        {
            if (FlagType == "Insert")
            {
                AutoSupplierCode();
            }
            dt.Rows.Clear();       
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtPartyCode.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("DistributorCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ContactPerson", typeof(string)));
            DtData.Columns.Add(new DataColumn("Designation", typeof(string)));
            DtData.Columns.Add(new DataColumn("Email", typeof(string)));
            DtData.Columns.Add(new DataColumn("PhoneNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ExtentionNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MobileNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("FaxNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdSupp.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["DistributorCode"] = Convert.ToString(com);
                DRow["ContactPerson"] = Convert.ToString(GrdSupp.Rows[i].Cells[0].Value);
                DRow["Designation"] = Convert.ToString(GrdSupp.Rows[i].Cells[1].Value);
                DRow["Email"] = Convert.ToString(GrdSupp.Rows[i].Cells[2].Value);
                DRow["PhoneNo"] = Convert.ToString(GrdSupp.Rows[i].Cells[3].Value);
                DRow["ExtentionNo"] = Convert.ToString(GrdSupp.Rows[i].Cells[4].Value);
                DRow["MobileNo"] = Convert.ToString(GrdSupp.Rows[i].Cells[5].Value);
                DRow["FaxNo"] = Convert.ToString(GrdSupp.Rows[i].Cells[6].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            dt = BL.DistributorMaster(com.ToString(), TxtPartyName.Text,CobImportDistributor.Text,CobTypeConcern.Text, TxtOffAdd.Text, TxtOffAdd1.Text, TxtCity.Text, TxtState.Text, TxtCountry.Text,
            TxtPincode.Text, TxtOffph.Text, TxtFax.Text, TxtBranch.Text, TxtDistributor.Text, TxtCredit.Text, TxtFacAdd.Text, TxtFacAdd1.Text,
            TxtCity1.Text, TxtState1.Text, TxtCountry1.Text, TxtPincode1.Text, TxtFacPh.Text, TxtEmail.Text, TxtTaxno.Text, TxtCstno.Text, TxtEccno.Text,
            TxtTinno.Text, TxtCollectorate.Text, CobManu.Text, CobComType.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, TmpInc, TxtMail.Text, TxtFax1.Text, TxtPan.Text, TxtRange.Text, TxtDivision.Text, txtSerTaxNo.Text, txtMobileNo.Text, txtMobileNo1.Text, txtAreaCode.Text, DtAllocate, CmbPartyType.Text, TxtBankName.Text, TxtAccNo.Text, TxtBranchBank.Text, TxtCityBank.Text, CobAccTyep.Text, TxtMICRNo.Text, TxtIFSC.Text,
            CobPayMode.Text, TxtBeneficiary.Text, TxtCreditli.Text, TxtCreditDays.Text,TxtPriceMonths.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectDistributorMaster("", "PartyNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtPartyName, DtSelect);
                //
                GrdSupp.Rows.Clear();
                AutoSupplierCode();
                FillGrid();
                //AutoGen();
                TxtPartyName.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }                      

        public void DisplayDtTable(String SupplierCode, String Type)
        {           
            GrdSupp.Rows.Clear();          
            con = SW.SwotConnection();
            con.Open();
            string PartyCode = Convert.ToString(GridSupplier.CurrentRow.Cells[0].Value);
            dt = BL.SelectDistributorMaster(SupplierCode, "SelectDt");
            if (dt.Rows.Count > 0)
            {
                GrdSupp.Rows.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSupp.Rows.Add();
                    GrdSupp.Rows[i].Cells[0].Value = dt.Rows[i]["ContactPerson"].ToString();
                    GrdSupp.Rows[i].Cells[1].Value = dt.Rows[i]["Designation"].ToString();
                    GrdSupp.Rows[i].Cells[2].Value = dt.Rows[i]["Email"].ToString();
                    GrdSupp.Rows[i].Cells[3].Value = dt.Rows[i]["PhoneNo"].ToString();
                    GrdSupp.Rows[i].Cells[4].Value = dt.Rows[i]["ExtentionNo"].ToString();
                    GrdSupp.Rows[i].Cells[5].Value = dt.Rows[i]["MobileNo"].ToString();
                    GrdSupp.Rows[i].Cells[6].Value = dt.Rows[i]["FaxNo"].ToString();
                }
            }           
        }

        public void DisplayHeaderTable(String SuppCode, String Type)
        {
            con = SW.SwotConnection();
            DataTable dt = new DataTable();
            dt = BL.SelectDistributorMaster(SuppCode, "SelectHd");
            if (dt.Rows.Count > 0)
            {
                TxtPartyName.Text = dt.Rows[0]["DistributorCode"].ToString();
                TxtPartyName.Text = dt.Rows[0]["DistributorName"].ToString();
                CobImportDistributor.Text = dt.Rows[0]["ImportVendor"].ToString();
                CobTypeConcern.Text = dt.Rows[0]["TypeConcern"].ToString();
                TxtOffAdd.Text = dt.Rows[0]["OfficeAddress1"].ToString();
                TxtOffAdd1.Text = dt.Rows[0]["OfficeAddress2"].ToString();
                TxtCity.Text = dt.Rows[0]["City"].ToString();
                TxtState.Text = dt.Rows[0]["State"].ToString();
                TxtCountry.Text = dt.Rows[0]["Country"].ToString();
                TxtPincode.Text = dt.Rows[0]["PinCode"].ToString();
                TxtOffph.Text = dt.Rows[0]["OfficePhone"].ToString();
                TxtFax.Text = dt.Rows[0]["Fax"].ToString();
                TxtBranch.Text = dt.Rows[0]["Branch"].ToString();
                TxtDistributor.Text = dt.Rows[0]["DistributorCode"].ToString();
                TxtCredit.Text = dt.Rows[0]["CreditDay"].ToString();
                TxtFacAdd.Text = dt.Rows[0]["FactoryAddress1"].ToString();
                TxtFacAdd1.Text = dt.Rows[0]["FactoryAddress2"].ToString();
                TxtCity1.Text = dt.Rows[0]["City1"].ToString();
                TxtState1.Text = dt.Rows[0]["State1"].ToString();
                TxtCountry1.Text = dt.Rows[0]["Country1"].ToString();
                TxtPincode1.Text = dt.Rows[0]["Pincode1"].ToString();
                TxtFacPh.Text = dt.Rows[0]["FactoryPhone"].ToString();
                TxtEmail.Text = dt.Rows[0]["Email"].ToString();
                TxtTaxno.Text = dt.Rows[0]["TaxNo"].ToString();
                TxtCstno.Text = dt.Rows[0]["CstNo"].ToString();
                TxtEccno.Text = dt.Rows[0]["EccNo"].ToString();
                TxtTinno.Text = dt.Rows[0]["TinNo"].ToString();
                TxtCollectorate.Text = dt.Rows[0]["Collectorate"].ToString();
                CobManu.Text = dt.Rows[0]["Manufacture"].ToString();
                CobComType.Text = dt.Rows[0]["Company"].ToString();
                TxtMail.Text = dt.Rows[0]["OfficeEmail"].ToString();
                TxtFax1.Text = dt.Rows[0]["FactoryFax"].ToString();
                TxtPan.Text = dt.Rows[0]["PanNo"].ToString();
                TxtRange.Text = dt.Rows[0]["Range"].ToString();
                TxtDivision.Text = dt.Rows[0]["Devition"].ToString();
                txtSerTaxNo.Text = dt.Rows[0]["ServiceTaxNo"].ToString();
                txtMobileNo.Text = dt.Rows[0]["MobileNo"].ToString();
                txtMobileNo1.Text = dt.Rows[0]["MobileNo1"].ToString();
                txtAreaCode.Text = dt.Rows[0]["AreaCode"].ToString();
                CmbPartyType.Text = dt.Rows[0]["DistributorType"].ToString();
                TxtBankName.Text = dt.Rows[0]["BankName"].ToString();
                TxtAccNo.Text = dt.Rows[0]["AccountNo"].ToString();
                TxtBranchBank.Text = dt.Rows[0]["BranchBank"].ToString();
                TxtCityBank.Text = dt.Rows[0]["CityBank"].ToString();
                CobAccTyep.Text = dt.Rows[0]["Account"].ToString();
                TxtMICRNo.Text = dt.Rows[0]["MICRNo"].ToString();
                TxtIFSC.Text = dt.Rows[0]["IFSCNo"].ToString();
                CobPayMode.Text = dt.Rows[0]["PayMode"].ToString();
                TxtBeneficiary.Text = dt.Rows[0]["Beneficiaryname"].ToString();
                TxtPanNo.Text = dt.Rows[0]["PanNo"].ToString();
                TxtCreditli.Text = dt.Rows[0]["CreditLimit"].ToString();
                TxtCreditDays.Text = dt.Rows[0]["CreditDays"].ToString();
                TxtPriceMonths.Text = dt.Rows[0]["PriceRevMonths"].ToString();
            }
        }
              
        private void TxtEmail_Validated(object sender, EventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" +
              @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" +
              @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                if (TxtEmail.Text.Length > 0)
                {
                    if (_EMail.IsMatch(TxtEmail.Text))
                    {

                    }
                    else
                    {
                        MessageBox.Show("E-Mail Expected");
                        TxtEmail.Clear();
                        TxtEmail.Focus();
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

        private void GrdSupp_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSupp, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSupp);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSupp.Rows.Insert(GrdSupp.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdSupp);                 
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
        }

        private void AutoSupplierCode()
        {
            if (StrAction == "Save" || StrAction == "Update")
            {               
                string str1;
                string TmpStr;
                con = SW.SwotConnection();
                con.Open();
                str1 = "select MAX(IncNo) INCNO from Tbl_DistributorHd";
                cmd = new SqlCommand(str1, con);
                SqlDataReader dr = cmd.ExecuteReader();
                while (dr.Read())
                {
                    TmpStr = dr["INCNO"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String MatNo = "ARD" + TmpInc;
                        TxtPartyCode.Text = MatNo.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String MatNo1 = "ARD" + TmpInc.ToString();
                        TxtPartyCode.Text = MatNo1.ToString();
                    }
                }
                SW.SwotConnection().Close();                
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
       
        private void TxtPincode1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtPincode1.Text, e);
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

        private void GrdSupp_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSupp.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdSupp.CurrentRow.Cells[0].Value) == null)
                {
                    GrdSupp.CurrentRow.Cells[1].ReadOnly = true;
                    GrdSupp.CurrentRow.Cells[2].ReadOnly = true;
                    GrdSupp.CurrentRow.Cells[3].ReadOnly = true;
                    GrdSupp.CurrentRow.Cells[4].ReadOnly = true;
                    GrdSupp.CurrentRow.Cells[5].ReadOnly = true;
                }
                else
                {
                    GrdSupp.CurrentRow.Cells[1].ReadOnly = false;
                    GrdSupp.CurrentRow.Cells[2].ReadOnly = false;
                    GrdSupp.CurrentRow.Cells[3].ReadOnly = false;
                    GrdSupp.CurrentRow.Cells[4].ReadOnly = false;
                    GrdSupp.CurrentRow.Cells[5].ReadOnly = false;
                    if (StrAction == "Save" || StrAction == "Update")
                    {
                        for (int i = 0; i < GrdSupp.RowCount - 1; i++)
                        {
                            System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" + @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" + @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                            if (Convert.ToString(GrdSupp.CurrentRow.Cells[2].Value) != "")
                            {
                                if (!_EMail.IsMatch(Convert.ToString(GrdSupp.CurrentRow.Cells[2].Value)))
                                {
                                    MessageBox.Show("Enter Valid E-mail ID", SW.strCompanyName);
                                    GrdSupp.CurrentRow.Cells[2].Value = "";
                                    //GrdSupp.CurrentRow.Cells[2].Selected = true;                               
                                }
                            }
                            System.Text.RegularExpressions.Regex PhoneNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                            if (Convert.ToString(GrdSupp.Rows[i].Cells[3].Value) != "")
                            {
                                if (!PhoneNo.IsMatch(Convert.ToString(GrdSupp.Rows[i].Cells[3].Value)))
                                {
                                    MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                                    GrdSupp.Rows[i].Cells[3].Value = "";
                                    //GrdSupp.CurrentRow.Cells[3].Selected = true;                               
                                }
                            }
                            System.Text.RegularExpressions.Regex ExtentionNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                            if (Convert.ToString(GrdSupp.Rows[i].Cells[4].Value) != "")
                            {
                                if (!ExtentionNo.IsMatch(Convert.ToString(GrdSupp.Rows[i].Cells[4].Value)))
                                {
                                    MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                                    GrdSupp.Rows[i].Cells[4].Value = "";
                                    //GrdSupp.CurrentRow.Cells[4].Selected = true;                               
                                }
                            }
                            System.Text.RegularExpressions.Regex MobileNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                            if (Convert.ToString(GrdSupp.Rows[i].Cells[5].Value) != "")
                            {
                                if (!MobileNo.IsMatch(Convert.ToString(GrdSupp.Rows[i].Cells[5].Value)))
                                {
                                    MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                                    GrdSupp.Rows[i].Cells[5].Value = "";
                                    //GrdSupp.CurrentRow.Cells[5].Selected = true;                               
                                }
                            }
                        }
                    }
                    LblRowInsert.Visible = true;
                    if (GrdSupp.RowCount > 1)
                    {
                        lblrow.Visible = true;
                    }
                    else
                    {
                        lblrow.Visible = false;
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

        private void GrdSupp_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkAddress_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkAddress.Checked == true)
                {
                    TxtFacAdd.Text = TxtOffAdd.Text;
                    TxtFacAdd1.Text = TxtOffAdd1.Text;
                    TxtCity1.Text = TxtCity.Text;
                    TxtState1.Text = TxtState.Text;
                    TxtEmail.Text = TxtMail.Text;
                    txtMobileNo1.Text = txtMobileNo.Text;
                    TxtCountry1.Text = TxtCountry.Text;
                    TxtPincode1.Text = TxtPincode.Text;
                    TxtFacPh.Text = TxtOffph.Text;
                    TxtFax1.Text = TxtFax.Text;
                }
                else if (ChkAddress.Checked == false)
                {
                    TxtFacAdd.Clear();
                    TxtFacAdd1.Clear();
                    TxtCity1.Clear();
                    TxtState1.Clear();
                    TxtEmail.Clear();
                    txtMobileNo1.Clear();
                    TxtCountry1.Clear();
                    TxtPincode1.Clear();
                    TxtFacPh.Clear();
                    TxtFax1.Clear();
                    TxtCity1.Clear();
                    TxtState1.Clear();
                    TxtCountry1.Clear();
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

        private void GrdSupp_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSupp);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDistributor_FormClosing(object sender, FormClosingEventArgs e)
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
       
        private void GrdSupp_Validated(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdSupp.RowCount - 1; i++)
                {
                    System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" + @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" + @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                    if (Convert.ToString(GrdSupp.CurrentRow.Cells[2].Value) != "")
                    {
                        if (!_EMail.IsMatch(Convert.ToString(GrdSupp.CurrentRow.Cells[2].Value)))
                        {
                            MessageBox.Show("E-Mail Expected", SW.strCompanyName);
                            GrdSupp.CurrentRow.Cells[2].Value = "";
                        }
                    }
                    System.Text.RegularExpressions.Regex PhoneNo = new System.Text.RegularExpressions.Regex("[0-9-,/\\ +]");
                    if (Convert.ToString(GrdSupp.Rows[i].Cells[3].Value) != "")
                    {
                        if (!PhoneNo.IsMatch(Convert.ToString(GrdSupp.Rows[i].Cells[3].Value)))
                        {
                            MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                            GrdSupp.Rows[i].Cells[3].Value = "";
                        }
                    }
                    System.Text.RegularExpressions.Regex ExtentionNo = new System.Text.RegularExpressions.Regex("[0-9-,/\\ +]");
                    if (Convert.ToString(GrdSupp.Rows[i].Cells[4].Value) != "")
                    {
                        if (!ExtentionNo.IsMatch(Convert.ToString(GrdSupp.Rows[i].Cells[4].Value)))
                        {
                            MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                            GrdSupp.Rows[i].Cells[4].Value = "";
                        }
                    }
                    System.Text.RegularExpressions.Regex MobileNo = new System.Text.RegularExpressions.Regex("[0-9-,/\\ +]");
                    if (Convert.ToString(GrdSupp.Rows[i].Cells[5].Value) != "")
                    {
                        if (!MobileNo.IsMatch(Convert.ToString(GrdSupp.Rows[i].Cells[5].Value)))
                        {
                            MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                            GrdSupp.Rows[i].Cells[5].Value = "";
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

        private void TxtCredit_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtCredit.Text), e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
                                  
        private void TxtSSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Distributor");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Distributor");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSupplierCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSPartyCode, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSupplierCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtSSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Distributor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Distributor");
                        FrmV.Show(this);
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

        private void TxtSSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Distributor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Distributor");
                    FrmV.Show(this);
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

        private void TxtSSupplierCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSPartyCode.Text != "")
                {
                    GridSupplier.Rows.Clear();
                    con = SW.SwotConnection();
                    DataTable dt = new DataTable();
                    dt = BL.SelectDistributorMaster(TxtSPartyCode.Text, "SelectHd");                    
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GridSupplier.Rows.Add();
                            GridSupplier.Rows[i].Cells[0].Value = dt.Rows[i]["DistributorCode"].ToString();
                            GridSupplier.Rows[i].Cells[1].Value = dt.Rows[i]["DistributorName"].ToString();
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
                if (TxtPartyCode.Text == "")
                {
                    MessageBox.Show("Party Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartyCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        for (int i = 0; i < GrdSupp.RowCount - 1; i++)
                        {
                            Count = 0;
                            for (int j = 0; j < GrdSupp.ColumnCount; j++)
                            {
                                if (Convert.ToString(GrdSupp.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdSupp.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdSupp.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdSupp.Rows[i].Cells[j].Value) == "")
                                {
                                    Count++;
                                    if (GrdSupp.ColumnCount == Count)
                                    {
                                        MessageBox.Show("Empty Row should not allow", SW.strCompanyName);
                                        GrdSupp.Focus();
                                        GrdSupp.Rows[i].Cells[0].Selected = true;
                                        GrdSupp.CurrentCell = GrdSupp.Rows[i].Cells[0];
                                        return;
                                    }
                                }
                            }
                        }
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdSupp.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    AutoSupplierCode();
                    //AutoGen();
                    TxtPartyName.Focus();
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
                TxtSPartyCode.Clear();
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

        private void FillGrid()
        {
            GridSupplier.Rows.Clear();
            con = SW.SwotConnection();
            DataTable dt = new DataTable();
            dt = BL.SelectDistributorMaster("", "Fill");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridSupplier.Rows.Add();
                    GridSupplier.Rows[i].Cells[0].Value = dt.Rows[i]["DistributorCode"].ToString();
                    GridSupplier.Rows[i].Cells[1].Value = dt.Rows[i]["DistributorName"].ToString();
                }
            }
        }

        private void TbCtrlSupplier_SelectedIndexChanged(object sender, EventArgs e)
        {           
            try
            {
                if (TbCtrlSupplier.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                        //DTP5.Enabled = true;
                        //GrdCashPayment.Rows.Clear();
                        //AutoGen();
                        AutoSupplierCode();
                    }
                    //BtnSubmit.Text = "&Submit";
                }
                if (TbCtrlSupplier.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    //GrdCashPayment.Rows.Clear();
                    //AutoGen();
                    AutoSupplierCode();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        //GrdCashPayment.Rows.Clear();
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        //CodeGen();
                        //AutoGen();
                        AutoSupplierCode();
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

        private void GridSupplier_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GridSupplier.CurrentRow.Cells[0].Value) != "")
                {
                    if (GridSupplier.CurrentCell.ColumnIndex == 2)
                    {
                      //  FrmDistributor_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtPartyCode.Text = Convert.ToString(GridSupplier.CurrentRow.Cells[0].Value);
                        TxtPartyName.Text = Convert.ToString(GridSupplier.CurrentRow.Cells[1].Value);
                        DisplayHeaderTable(Convert.ToString(GridSupplier.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GridSupplier.CurrentRow.Cells[0].Value), "SelectDt");
                        TbCtrlSupplier.SelectedTab = Add;
                        TxtPartyName.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GridSupplier.CurrentCell.ColumnIndex == 3)
                    {
                        //FrmDistributor_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectDistributorMaster(Convert.ToString(GridSupplier.CurrentRow.Cells[0].Value), "Delete");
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
                                DtSelect = BL.SelectDistributorMaster("", "PartyNameAutoComplete");
                                SW.SWSetAutoCompleteTextBox(TxtPartyName, DtSelect);
                                ///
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

        private void GridSupplier_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridSupplier);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSupplier_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridSupplier);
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

        private void TxtFax_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtFacPh_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtMobileNo1_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtFax1_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmDistributor_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Distributor", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Distributor", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        

       
         

      

        
    }
}