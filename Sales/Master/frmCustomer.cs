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
    public partial class FrmCustomer : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;
        DataTable dt = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        // SqlConnection con;
        //SqlCommand cmd;
        int Count = 0;
        DataTable dt4 = new DataTable();
        DataTable dt5 = new DataTable();
        DataTable dt6 = new DataTable();
        DataTable dt3 = new DataTable();
        DataTable dt2 = new DataTable();
        DataTable dt1 = new DataTable();

        Label lblCusType = new Label();
        Label lblSupplyType = new Label();
        Label lblClaimFlag = new Label();

        public FrmCustomer()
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


        private void FrmCustomer_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdCust);
                SW.SWRowHeaderNo(GrdCust);
                //SW.SWGridColor(GridCustomer);
                //SW.SWRowHeaderNo(GridCustomer);
                SW.SetFunctionalrights("Marketing", "Customer");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                if (MdlAuto.StrAdd == "0")
                {
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    BtnSubmit.Enabled = true;
                }

                //FillGrid();
                CmbCustomerType.Focus();
                ChkBillLock.Visible = false;
                AutoComplete();
                CmbStatus.SelectedIndex = 0;

                label45.Visible = false;
                TxtTDS.Visible = false;
                TxtTaxPer.Visible = false;
                label47.Visible = false;
                label46.Visible = false;
                TxtTdsLimit.Visible = false;
                label40.Visible = false;
                TxtTCS.Visible = false;
                TxtTaxPercentage.Visible = false;
                TxtTcsLimit.Visible = false;
                label42.Visible = false;
                label41.Visible = false;

                //if (chkpancard.Checked == true)
                //{
                //    label40.Visible = true;
                //    TxtTCS.Visible = true;
                //    TxtTaxPercentage.Visible = true;
                //    TxtTcsLimit.Visible = true;
                //    label42.Visible = true;
                //}
                //else
                //{
                //    label40.Visible = false;
                //    TxtTCS.Visible = false;
                //    TxtTaxPercentage.Visible = false;
                //    TxtTcsLimit.Visible = false;
                //    label42.Visible = false;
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

        public void AutoComplete()
        {
            dt = BL.SelectCustomerMaster("", "AutoCompCustName", "", "","");
            SW.SWSetAutoCompleteTextBox(TxtCustName, dt);

            dt1 = BL.SelectCustomerMaster("", "AutoCompShortName", "", "","");
            SW.SWSetAutoCompleteTextBox(TxtShortName, dt1);

            dt3 = BL.SelectCustomerMaster("", "AutoCompDivision", "", "","");
            SW.SWSetAutoCompleteTextBox(TxtDivision, dt3);

            dt4 = BL.SelectCustomerMaster("", "AutoCompRegion", "", "","");
            SW.SWSetAutoCompleteTextBox(TxtRange, dt4);

            dt5 = BL.SelectCustomerMaster("", "AutoCompCity", "", "","");
            SW.SWSetAutoCompleteTextBox(TxtCity, dt5);

            dt6 = BL.SelectCustomerMaster("", "AutoCompState", "", "","");
            SW.SWSetAutoCompleteTextBox(TxtState, dt6);
        }
        private void FrmCustomer_KeyPress(object sender, KeyPressEventArgs e)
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
                case "Customer":
                    SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_CustomerHt", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Price":
                    SW.SWComSearch("select distinct PanelType,PanelNo,LocationCode from Tbl_PanelPriceHd", "Price", "PanelType", "PanelNo", this, "", "Panel Type", "Panel No", "Asc", "LocationCode", "Location Code", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Department":
                    SW.SWComSearch("select distinct DepartmentCode,DepartmentName from Tbl_DepartmentMaster", "Department", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "AccountLedger":
                    SW.SWComSearch("Select distinct  AccCode ,AccName ,MainGroup  from Tbl_Account", "AccountLedger", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "MainGroup", "Main Group", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ED":
                    SW.SWComSearch("select distinct TaxCode,percentage  from Tbl_TaxMaster", "ED", "TaxCode", "TaxName", this, "", "Tax Code", "Tax Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Service":
                    SW.SWComSearch("select distinct TaxCode,percentage  from Tbl_TaxMaster", "Service", "TaxCode", "TaxName", this, "", "ServiceTax Code", "ServiceTax Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Sales":
                    SW.SWComSearch("select distinct TaxCode,percentage  from Tbl_TaxMaster", "Sales", "TaxCode", "TaxName", this, "", "SalesTax Code", "SalesTax Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "State":
                    SW.SWComSearch("select distinct StateCode,StateName from Tbl_State", "State", "StateCode", "StateName", this, "", "State Code", "State Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "State1":
                    SW.SWComSearch("select distinct StateCode,StateName from Tbl_State", "State1", "StateCode", "StateName", this, "", "State Code", "State Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;


                case "BusinessVertical":
                    SW.SWComSearch("select distinct BusinessVerticalCode,BusinessVerticalName from Tbl_businessVertical", "BusinessVertical", "BusinessVerticalCode", "BusinessVerticalName", this, "", "Business Vertical Code", "Business Vertical Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "TCS":
                    String date = SW.SWDateNow().ToString("dd/MM/yyyy");
                    SW.SWComSearch("select TaxCode,percentage from Tbl_TaxMaster  where TaxGroupName='TCS' and  CONVERT(VARCHAR(10),'" + date + "',103) >= EffectiveFrom", "TCS", "TaxCode", "percentage", this, "", "Tax Code", "Tax %", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "TDS":
                    String date1 = SW.SWDateNow().ToString("dd/MM/yyyy");
                    SW.SWComSearch("select TaxCode,percentage from Tbl_TaxMaster  where TaxGroupName='TDS' and  CONVERT(VARCHAR(10),'" + date1 + "',103) >= EffectiveFrom", "TDS", "TaxCode", "percentage", this, "", "Tax Code", "Tax %", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Customer":
                    TxtSCustomerCode.Text = FrmView.listvar;
                    break;
                case "State":
                    //txtStateCode.Text = FrmView.listvar;
                    TxtState.Text = FrmView.ListSubVar;
                    break;

                case "State1":
                    //txtStateCode.Text = FrmView.listvar;
                    TxtState1.Text = FrmView.ListSubVar;
                    break;

                case "Department":
                    int RowCount = GrdCust.RowCount;
                    if ((GrdCust.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdCust, FrmView.listvar, 1))
                        {
                            RowCount = GrdCust.RowCount;
                            GrdCust.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdCust.Rows[RowCount - 2].Cells[8].Value = FrmView.listvar;
                            GrdCust.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdCust.CurrentCell = GrdCust.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This DepartMentCode Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdCust, FrmView.listvar, 1))
                        {
                            RowCount = GrdCust.RowCount;
                            GrdCust.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdCust.Rows[RowCount - 2].Cells[8].Value = FrmView.listvar;
                            GrdCust.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdCust.CurrentCell = GrdCust.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This DepartMentCode Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
                case "ED":
                    txtEd.Text = FrmView.listvar;
                    txtEdName.Text = FrmView.ListSubVar;

                    servicetypefill();
                    break;
                case "Service":
                    //txtservicetax.Text = FrmView.listvar;
                    //txtservicetaxper.Text = FrmView.ListSubVar;
                    break;
                case "BusinessVertical":
                    TxtBusinessVertical.Text = FrmView.listvar;
                    ///txtsalesname.Text = FrmView.ListSubVar;
                    break;
                case "AccountLedger":
                    txtAccountLedger.Text = FrmView.listvar;
                    txtaccountName.Text = FrmView.ListSubVar;
                    break;

                case "TCS":
                    TxtTCS.Text = FrmView.listvar;
                    TxtTaxPercentage.Text = FrmView.ListSubVar;
                    TxtTcsLimit.Text = "5000000";
                    break;


                case "TDS":
                    TxtTDS.Text = FrmView.listvar;
                    TxtTaxPer.Text = FrmView.ListSubVar;
                    TxtTdsLimit.Text = "100000000 ";
                    break;
            }
        }
        public void servicetypefill()
        {
            dt = BL.SelectCustomerMaster("", "Checkstate", "", "","");
            if (dt.Rows.Count > 0)
            {
                //CmbSalesTax.Text = "VAT";
            }
            else if (dt.Rows.Count == 0)
            {
                //CmbSalesTax.Text = "CST";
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

        //private void AutoGen()
        //{
        //    TxtCity.Text = "CHENNAI";
        //    TxtCity1.Text = "CHENNAI";
        //    TxtState.Text = "TAMILNADU";
        //    TxtState1.Text = "TAMILNADU";
        //    TxtCountry.Text = "INDIA";
        //    TxtCountry1.Text = "INDIA";
        //}

        private void InsertTable(string FlagType)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                AutoCustomerCode();
            }
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtCustCode.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ContactPerson", typeof(string)));
            DtData.Columns.Add(new DataColumn("DepartmentName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Designation", typeof(string)));
            DtData.Columns.Add(new DataColumn("Email", typeof(string)));
            DtData.Columns.Add(new DataColumn("PhoneNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ExtentionNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MobileNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtData.Columns.Add(new DataColumn("FaxNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("DeptCode", typeof(string)));

            for (int i = 0; i < GrdCust.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["CustomerCode"] = Convert.ToString(com);
                DRow["ContactPerson"] = Convert.ToString(GrdCust.Rows[i].Cells[0].Value);
                DRow["DeptCode"] = Convert.ToString(GrdCust.Rows[i].Cells[8].Value);
                DRow["Designation"] = Convert.ToString(GrdCust.Rows[i].Cells[2].Value);
                DRow["Email"] = Convert.ToString(GrdCust.Rows[i].Cells[3].Value);
                DRow["PhoneNo"] = Convert.ToString(GrdCust.Rows[i].Cells[4].Value);
                DRow["ExtentionNo"] = Convert.ToString(GrdCust.Rows[i].Cells[5].Value);
                DRow["MobileNo"] = Convert.ToString(GrdCust.Rows[i].Cells[6].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DRow["FaxNo"] = Convert.ToString(GrdCust.Rows[i].Cells[7].Value);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("InvoiceNoofCopy", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINo", typeof(int)));
            for (int i = 0; i < GridCopy.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["CustomerCode"] = Convert.ToString(com);
                DRow1["InvoiceNoofCopy"] = Convert.ToString(GridCopy.Rows[i].Cells[0].Value);
                DRow1["SINo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

           

            int BillLock = 0;
            if (ChkBillLock.Checked == true)
            {
                BillLock = 1;
            }

            int Pancard = 0;
            if (chkpancard.Checked == true)
            {
                Pancard = 1;
            }

            if (chkpancard.Checked == true)
            {
               
            }
            else
            {
                //label40.Visible = false;
                TxtTCS.Clear();
                TxtTCS.Clear();
                TxtTcsLimit.Text = "0.00";
                //label42.Visible = false;
            }
            int Distance = 0;

            if (txtODistance.Text != "")
            {
                Distance = Convert.ToInt32(txtODistance.Text.ToString());
            }

            int tds = 0;
            if (chktds.Checked == true)
            {
                tds = 1;
            }
            else
            {
                //label40.Visible = false;
                TxtTDS.Clear();
                TxtTaxPer.Clear();
                TxtTdsLimit.Text = "0.00";
                //label42.Visible = false;
            }

            dt = BL.CustomerMaster(com.ToString(), TxtCustName.Text, TxtOffAdd.Text, TxtOffAdd1.Text, TxtCity.Text, TxtState.Text, TxtCountry.Text,
             TxtPincode.Text, TxtOffph.Text, TxtFax.Text, TxtBranch.Text, TxtVendor.Text, TxtCredit.Text, TxtFacAdd.Text, TxtFacAdd1.Text,
             TxtCity1.Text, TxtState1.Text, TxtCountry1.Text, TxtPincode1.Text, TxtFacPh.Text, TxtEmail.Text, TxtCINNo.Text, TxtCstno.Text, TxtEccno.Text,
             TxtTinno.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, TmpInc, TxtMail.Text,
             TxtFax1.Text, TxtPan.Text, TxtRange.Text, TxtDivision.Text, txtSerTaxNo.Text, txtMobileNo.Text, txtMobileNo1.Text, txtCommRate.Text,
             DtAllocate, TxtShortName.Text, TxtBanker.Text, TxtAccNo.Text, CmbPaymentMode.Text, TxtCreditlimit.Text, CmbType.Text, CmbAffildiated.Text,
             CmbStatuary.Text, CmbCustomerType.Text, CmbStatus.Text, CmbDealerType.Text, CboBillLock.Text, BillLock, txtEd.Text, CmbGst.Text, txtGst.Text, txtArn.Text, txtEdName.Text,
             TxtTransport.Text, TxtIDName.Text, TxtDistance.Text, TxtVehileNo.Text, TxtETransport.Text, DtAllocate1, TxtBusinessVertical.Text, txtAccountLedger.Text,
             TxtTCS.Text, TxtTcsLimit.Text, Pancard, TxtTDS.Text, TxtTdsLimit.Text, tds, TxtTaxPer.Text, lblCusType.Text.ToString(), lblClaimFlag.Text.ToString(), lblSupplyType.Text.ToString(), Distance);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                CmbGst.SelectedIndex = -1;
                txtGst.Clear();
                txtArn.Clear();
                TxtTransport.Clear();
                TxtETransport.Clear();
                TxtIDName.Clear();
                TxtDistance.Clear();
                TxtVehileNo.Clear();
                SW.SetFunctionalrights("Marketing", "Customer");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                if (MdlAuto.StrAdd == "0")
                {
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    BtnSubmit.Enabled = true;
                }
                BtnSubmit.Text = "&Submit";
                GrdCust.Rows.Clear();
                GridCopy.Rows.Clear();
                FillGrid();
                CmbCustomerType.Enabled = true;
                ChkBillLock.Checked = false;
                ChkBillLock.Visible = false;
                AutoComplete();
                CmbCustomerType.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }


        public void DisplayDtTable(String CustomerCode, String Type)
        {
            GrdCust.Rows.Clear();
            int CurrentRow = GridCustomer.Row;
            string CustomeCode = Convert.ToString(GridCustomer[CurrentRow, 1].ToString());
            dt = BL.SelectCustomerMaster(CustomeCode, "SelectDt", "", "","");
            if (dt.Rows.Count > 0)
            {
                GrdCust.Rows.Clear();

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdCust.Rows.Add();
                    GrdCust.Rows[i].Cells[0].Value = dt.Rows[i]["ContactPerson"].ToString();
                    GrdCust.Rows[i].Cells[1].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", dt.Rows[i]["DepartMentCode"].ToString());
                    GrdCust.Rows[i].Cells[2].Value = dt.Rows[i]["Designation"].ToString();
                    GrdCust.Rows[i].Cells[3].Value = dt.Rows[i]["Email"].ToString();
                    GrdCust.Rows[i].Cells[4].Value = dt.Rows[i]["PhoneNo"].ToString();
                    GrdCust.Rows[i].Cells[5].Value = dt.Rows[i]["ExtentionNo"].ToString();
                    GrdCust.Rows[i].Cells[6].Value = dt.Rows[i]["MobileNo"].ToString();
                    GrdCust.Rows[i].Cells[7].Value = dt.Rows[i]["FaxNo"].ToString();
                    GrdCust.Rows[i].Cells[8].Value = dt.Rows[i]["DepartMentCode"].ToString();

                }
            }
        }
        public void DisplayDtTable1(String CustomerCode, String Type)
        {
            GridCopy.Rows.Clear();
            int CurrentRow = GridCustomer.Row;
            string CustomeCode = Convert.ToString(GridCustomer[CurrentRow, 1].ToString());
            dt = BL.SelectCustomerMaster(CustomeCode, "SelectDt1", "", "","");
            if (dt.Rows.Count > 0)
            {
                GridCopy.Rows.Clear();

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridCopy.Rows.Add();
                    GridCopy.Rows[i].Cells[0].Value = dt.Rows[i]["InvoiceNoofCopy"].ToString();
                }
            }
        }

        public void DisplayHeaderTable(String CustomerCode, String Type)
        {
            int CurrentRow = GridCustomer.Row;
            string CustomeCode = Convert.ToString(GridCustomer[CurrentRow, 1].ToString());
            dt = BL.SelectCustomerMaster(CustomeCode, "SelectHd", "", "", "");
            //DataTable TCSLimit = new DataTable();
            //TCSLimit = BL.SelectCustomerMaster(CustomeCode, "TCSLimit","", "",SW.AccountYear());

            if (dt.Rows.Count > 0)
            {
                TmpInc = dt.Rows[0]["IncNo"].ToString();
                TxtCustName.Text = dt.Rows[0]["CustomerName"].ToString();
                TxtOffAdd.Text = dt.Rows[0]["OfficeAddress1"].ToString();
                TxtOffAdd1.Text = dt.Rows[0]["OfficeAddress2"].ToString();
                TxtCity.Text = dt.Rows[0]["City"].ToString();
                TxtState.Text = dt.Rows[0]["State"].ToString();
                TxtCountry.Text = dt.Rows[0]["Country"].ToString();
                TxtPincode.Text = dt.Rows[0]["PinCode"].ToString();
                TxtOffph.Text = dt.Rows[0]["OfficePhone"].ToString();
                TxtFax.Text = dt.Rows[0]["Fax"].ToString();
                TxtBranch.Text = dt.Rows[0]["Branch"].ToString();
                TxtVendor.Text = dt.Rows[0]["VendorCode"].ToString();
                TxtCredit.Text = dt.Rows[0]["CreditDay"].ToString();
                TxtFacAdd.Text = dt.Rows[0]["FactoryAddress1"].ToString();
                TxtFacAdd1.Text = dt.Rows[0]["FactoryAddress2"].ToString();
                TxtCity1.Text = dt.Rows[0]["City1"].ToString();
                TxtState1.Text = dt.Rows[0]["State1"].ToString();
                TxtCountry1.Text = dt.Rows[0]["Country1"].ToString();
                TxtPincode1.Text = dt.Rows[0]["Pincode1"].ToString();
                TxtFacPh.Text = dt.Rows[0]["FactoryPhone"].ToString();
                TxtEmail.Text = dt.Rows[0]["Email"].ToString();
                TxtCINNo.Text = dt.Rows[0]["CINNo"].ToString();
                TxtCstno.Text = dt.Rows[0]["CstNo"].ToString();
                TxtEccno.Text = dt.Rows[0]["EccNo"].ToString();
                TxtTinno.Text = dt.Rows[0]["TinNo"].ToString();
                TxtMail.Text = dt.Rows[0]["OfficeEmail"].ToString();
                TxtFax1.Text = dt.Rows[0]["FactoryFax"].ToString();
                TxtPan.Text = dt.Rows[0]["PanNo"].ToString();
                TxtRange.Text = dt.Rows[0]["RangeDevition"].ToString();
                TxtDivision.Text = dt.Rows[0]["Division"].ToString();
                txtSerTaxNo.Text = dt.Rows[0]["ServiceTaxNo"].ToString();
                txtMobileNo.Text = dt.Rows[0]["MobileNo"].ToString();
                txtMobileNo1.Text = dt.Rows[0]["MobileNo1"].ToString();
                txtCommRate.Text = dt.Rows[0]["CommissionRate"].ToString();
                TxtShortName.Text = dt.Rows[0]["ShortName"].ToString();
                TxtBanker.Text = dt.Rows[0]["Banker"].ToString();
                TxtAccNo.Text = dt.Rows[0]["AccountNo"].ToString();
                CmbPaymentMode.Text = dt.Rows[0]["PaymentMode"].ToString();
                TxtCreditlimit.Text = dt.Rows[0]["CreditLimit"].ToString();
                CmbType.Text = dt.Rows[0]["ManufactureType"].ToString();
                CmbAffildiated.Text = dt.Rows[0]["Affilidiated"].ToString();
                CmbStatuary.Text = dt.Rows[0]["StatuaryForm"].ToString();
                CmbStatus.Text = dt.Rows[0]["CustomerStatus"].ToString();
                CmbCustomerType.Text = dt.Rows[0]["CustomerType"].ToString();
                CmbDealerType.Text = dt.Rows[0]["DealerType"].ToString();
                CboBillLock.Text = dt.Rows[0]["Lockcustomer"].ToString();
                txtEd.Text = dt.Rows[0]["GST"].ToString();
                txtAccountLedger.Text = Convert.ToString(dt.Rows[0]["AccountLedger"]);
                txtaccountName.Text = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode", Convert.ToString(dt.Rows[0]["AccountLedger"]));
                txtEdName.Text = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "TaxCode", dt.Rows[0]["GST"].ToString());
                //txtservicetax.Text = dt.Rows[0]["ServiceTax"].ToString();
                //txtservicetaxper.Text = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "TaxCode", dt.Rows[0]["ServiceTax"].ToString());
                //txtsalesper.Text = dt.Rows[0]["SalesTax"].ToString();
                //txtsalesname.Text = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "TaxCode", dt.Rows[0]["SalesTax"].ToString());
                //CmbSalesTax.Text = dt.Rows[0]["SalesTaxType"].ToString();
                CmbGst.Text = dt.Rows[0]["GstInType"].ToString();
                txtArn.Text = dt.Rows[0]["ArnNo"].ToString();
                txtGst.Text = dt.Rows[0]["GstInNo"].ToString();
                TxtTransport.Text = dt.Rows[0]["TransporterNo"].ToString();
                TxtIDName.Text = dt.Rows[0]["TransporterIDName"].ToString();
                TxtDistance.Text = dt.Rows[0]["Approximatedis"].ToString();
                TxtVehileNo.Text = dt.Rows[0]["VehicleNo"].ToString();
                TxtETransport.Text = dt.Rows[0]["EWayTransporter"].ToString();
                CmbCustomerType.Enabled = false;
                ChkBillLock.Visible = true;
                ChkBillLock.Checked = false;
                TxtBusinessVertical.Text = dt.Rows[0]["BusinessVertical"].ToString();

                cmbClaimRefundFlag.Text = dt.Rows[0]["ClaimRefundFlag"].ToString();


                if (dt.Rows[0]["CustTypeapi"].ToString() == "U")
                {
                    cmbCusTypes.Text = "UIN";
                }
                else if (dt.Rows[0]["CustTypeapi"].ToString() == "C")
                {
                    cmbCusTypes.Text = "Composition";
                }




             
                    cmbSupplyType.Text = dt.Rows[0]["SupplyType"].ToString();
               
                // cmbSupplyType.Text = dt.Rows[0]["SupplyType"].ToString();
                txtODistance.Text = dt.Rows[0]["Distance"].ToString();


                if (Convert.ToString(dt.Rows[0]["ChkPanCard"].ToString()) != "")
                {
                    if (Convert.ToDouble(dt.Rows[0]["ChkPanCard"].ToString()) == 1)
                    {
                        chkpancard.Checked = true;
                        label40.Visible = true;
                        TxtTCS.Visible = true;
                        TxtTaxPercentage.Visible = true;
                        TxtTcsLimit.Visible = true;
                        label42.Visible = true;
                        label41.Visible = true;
                    }
                    else
                    {
                        chkpancard.Checked = false;
                    }
                }

                else
                {
                    chkpancard.Checked = false;
                }

                if (Convert.ToString(dt.Rows[0]["chktds"].ToString()) != "")
                {
                    if (Convert.ToDouble(dt.Rows[0]["chktds"].ToString()) == 1)
                    {
                        chktds.Checked = true;
                        label45.Visible = true;
                        TxtTDS.Visible = true;
                        TxtTaxPer.Visible = true;
                        label47.Visible = true;
                        label46.Visible = true;
                        TxtTdsLimit.Visible = true;
                    }
                    else
                    {
                        chktds.Checked = false;
                        label45.Visible = false;
                        TxtTDS.Visible = false;
                        TxtTaxPer.Visible = false;
                        label47.Visible = false;
                        label46.Visible = false;
                        TxtTdsLimit.Visible = false;
                    }


                    TxtTCS.Text = dt.Rows[0]["TaxCode"].ToString();
                    TxtTaxPercentage.Text = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "TaxCode", Convert.ToString(dt.Rows[0]["TaxCode"]));
                    if (Convert.ToString(dt.Rows[0]["TCSLimit"].ToString()) == "")
                    {
                        TxtTcsLimit.Text = "0.00";
                    }
                    else
                    {
                        TxtTcsLimit.Text = dt.Rows[0]["TCSLimit"].ToString();
                    }

                    if (Convert.ToString(dt.Rows[0]["TDSLimit"].ToString()) == "")
                    {
                        TxtTdsLimit.Text = "0.00";
                    }
                    else
                    {
                        TxtTdsLimit.Text = dt.Rows[0]["TDSLimit"].ToString();
                    }
                    //Double TCSLimit1 = Convert.ToDouble(TxtTcsLimit.Text);
                    //if (TCSLimit1 >= 5000000)
                    //{
                    //    MessageBox.Show("TCS Limit is Crossed " + TCSLimit.Rows[0]["TCSLimit"].ToString(), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //}
                }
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

        private void GrdCust_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCust, 1, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdCust.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdCust);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCust.Rows.Insert(GrdCust.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCust);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void AutoCustomerCode()
        {
            if (StrAction == "Save")
            {
                string TmpStr;
                if (CmbCustomerType.Text == "TEMPORARY")
                {
                    //dt = BL.SelectCustomerMaster(CmbCustomerType.Text, "Inc", "", "","");

                    dt = BL.SelectCustomerMaster(CmbCustomerType.Text, "Inc1", "", "", "");
                    
                    if (dt.Rows.Count > 0)
                    {
                        TmpStr = dt.Rows[0]["INCNO"].ToString();
                        if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                        {
                            TmpInc = "001";
                            String MatNo = "CT" + TmpInc;
                            TxtCustCode.Text = MatNo.ToString();
                        }
                        else
                        {
                            TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                            String MatNo1 = "CT" + TmpInc.ToString();
                            TxtCustCode.Text = MatNo1.ToString();
                        }
                    }
                }
                else if (CmbCustomerType.Text == "CUSTOMER" || CmbCustomerType.Text == "SEZ")
                {
                   // dt = BL.SelectCustomerMaster(CmbCustomerType.Text, "Inc", "", "","");
                    dt = BL.SelectCustomerMaster("", "Inc", "", "", "");

                    if (dt.Rows.Count > 0)
                    {
                        TmpStr = dt.Rows[0]["INCNO"].ToString();
                        if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                        {
                            TmpInc = "001";
                            String MatNo = "C" + TmpInc;
                            TxtCustCode.Text = MatNo.ToString();
                        }
                        else
                        {
                            TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                            String MatNo2 = "C" + TmpInc.ToString();
                            TxtCustCode.Text = MatNo2.ToString();
                        }
                    }
                }
            }
        }

        private void TxtCustName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCustName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_CustomerHt", "CustomerName", TxtCustName.Text) == false)
                        {
                            TxtCustName.Text = "";
                            TxtCustName.Focus();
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

        private void TxtMail_Validated(object sender, EventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" +
                @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" + @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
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

        private void TxtCustCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCustCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_CustomerHt", "CustomerCode", TxtCustCode.Text) == false)
                        {
                            TxtCustCode.Text = "";
                            TxtCustCode.Focus();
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

        private void GrdCust_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdCust.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdCust.CurrentRow.Cells[0].Value) == null)
                {
                    GrdCust.CurrentRow.Cells[1].ReadOnly = true;
                    GrdCust.CurrentRow.Cells[2].ReadOnly = true;
                    GrdCust.CurrentRow.Cells[3].ReadOnly = true;
                    GrdCust.CurrentRow.Cells[4].ReadOnly = true;
                    GrdCust.CurrentRow.Cells[5].ReadOnly = true;
                    GrdCust.CurrentRow.Cells[6].ReadOnly = true;
                }
                else
                {
                    GrdCust.CurrentRow.Cells[1].ReadOnly = false;
                    GrdCust.CurrentRow.Cells[2].ReadOnly = false;
                    GrdCust.CurrentRow.Cells[3].ReadOnly = false;
                    GrdCust.CurrentRow.Cells[4].ReadOnly = false;
                    GrdCust.CurrentRow.Cells[5].ReadOnly = false;
                    GrdCust.CurrentRow.Cells[6].ReadOnly = false;
                    if (StrAction == "Save" || StrAction == "Update")
                    {
                        for (int i = 0; i < GrdCust.RowCount - 1; i++)
                        {
                            System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" + @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" + @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                            if (Convert.ToString(GrdCust.CurrentRow.Cells[3].Value) != "")
                            {
                                if (!_EMail.IsMatch(Convert.ToString(GrdCust.CurrentRow.Cells[3].Value)))
                                {
                                    MessageBox.Show("Enter Valid E-mail ID", SW.strCompanyName);
                                    GrdCust.CurrentRow.Cells[3].Value = "";
                                }
                            }
                            System.Text.RegularExpressions.Regex PhoneNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                            if (Convert.ToString(GrdCust.Rows[i].Cells[4].Value) != "")
                            {
                                if (!PhoneNo.IsMatch(Convert.ToString(GrdCust.Rows[i].Cells[4].Value)))
                                {
                                    MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                                    GrdCust.Rows[i].Cells[4].Value = "";
                                }
                            }
                            System.Text.RegularExpressions.Regex ExtentionNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                            if (Convert.ToString(GrdCust.Rows[i].Cells[5].Value) != "")
                            {
                                if (!ExtentionNo.IsMatch(Convert.ToString(GrdCust.Rows[i].Cells[5].Value)))
                                {
                                    MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                                    GrdCust.Rows[i].Cells[5].Value = "";
                                }
                            }
                            System.Text.RegularExpressions.Regex MobileNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                            if (Convert.ToString(GrdCust.Rows[i].Cells[6].Value) != "")
                            {
                                if (!MobileNo.IsMatch(Convert.ToString(GrdCust.Rows[i].Cells[6].Value)))
                                {
                                    MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                                    GrdCust.Rows[i].Cells[6].Value = "";
                                }
                            }
                        }
                        LblRowInsert.Visible = true;
                        if (GrdCust.RowCount > 1)
                        {
                            lblrow.Visible = true;
                        }
                        else
                        {
                            lblrow.Visible = false;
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

        private void GrdCust_CellLeave(object sender, DataGridViewCellEventArgs e)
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
                    txtMobileNo1.Text = txtMobileNo.Text;
                    TxtState1.Text = TxtState.Text;
                    TxtEmail.Text = TxtMail.Text;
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

        private void GrdCust_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCust);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCustomer_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Marketing", "Customer");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
                if (MdlAuto.StrAdd == "0")
                {
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    BtnSubmit.Enabled = true;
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

        private void GrdCust_Validated(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdCust.RowCount - 1; i++)
                {
                    System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" + @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" + @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                    if (Convert.ToString(GrdCust.CurrentRow.Cells[3].Value) != "")
                    {
                        if (!_EMail.IsMatch(Convert.ToString(GrdCust.CurrentRow.Cells[3].Value)))
                        {
                            MessageBox.Show("E-Mail Expected", SW.strCompanyName);
                            GrdCust.CurrentRow.Cells[3].Value = "";
                        }
                    }
                    System.Text.RegularExpressions.Regex PhoneNo = new System.Text.RegularExpressions.Regex("[0-9-,/\\ +]");
                    if (Convert.ToString(GrdCust.Rows[i].Cells[4].Value) != "")
                    {
                        if (!PhoneNo.IsMatch(Convert.ToString(GrdCust.Rows[i].Cells[4].Value)))
                        {
                            MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                            GrdCust.Rows[i].Cells[4].Value = "";
                        }
                    }
                    System.Text.RegularExpressions.Regex ExtentionNo = new System.Text.RegularExpressions.Regex("[0-9-,/\\ +]");
                    if (Convert.ToString(GrdCust.Rows[i].Cells[5].Value) != "")
                    {
                        if (!ExtentionNo.IsMatch(Convert.ToString(GrdCust.Rows[i].Cells[5].Value)))
                        {
                            MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                            GrdCust.Rows[i].Cells[5].Value = "";
                        }
                    }
                    System.Text.RegularExpressions.Regex MobileNo = new System.Text.RegularExpressions.Regex("[0-9-,/\\ +]");
                    if (Convert.ToString(GrdCust.Rows[i].Cells[6].Value) != "")
                    {
                        if (!MobileNo.IsMatch(Convert.ToString(GrdCust.Rows[i].Cells[6].Value)))
                        {
                            MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                            GrdCust.Rows[i].Cells[6].Value = "";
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
            //try
            //{
            //    SW.SWNumeric(TxtCredit.Text, e);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TbCtrlCustomer_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlCustomer.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                    }
                }
                if (TbCtrlCustomer.SelectedTab.Text == "Edit")
                {
                    //FillGrid();
                    SW.SWCntrlsClear(this);
                    GrdCust.Rows.Clear();
                    StrAction = "Cancel";

                    SW.SWFormButtonStatus(this, "Cancel");
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    FillGrid();

                    CmbCustomerType.Enabled = true;
                    CmbCustomerType.Focus();
                    AutoComplete();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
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
            finally
            {
                //TheReader.Close();
                //con.Close();
                //TxtCustCode.Focus();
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

                    //if (SW.ChkReverseData("This Customer", "Tbl_CustItemHd", "CustomerCode",TxtCustCode.Text, "", "", "Customer Vs Part Mapping")==false)
                    //{
                    //    return;
                    //}

                }

                if (txtGst.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        //if (SW.ChkRepeatData("Tbl_CustomerHt", "GstInNo", txtGst.Text) == false)
                        //{
                        //    // txtGst.Text = "";
                        //    //txtGst.Focus();
                        //}
                    }
                    else
                    {
                        dt = BL.SelectGST(TxtCustCode.Text, "Customer", txtGst.Text);
                        if (dt.Rows.Count > 0)
                        {
                            if (Convert.ToDouble(dt.Rows[0]["count"]) > 0)
                            {
                                // MessageBox.Show("GSTInNo is already Exist", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                                //tabControl1.SelectedTab = Other;
                                // txtGst.Text = "";
                                // txtGst.Focus();
                            }
                        }
                    }
                }
                if (MdlAuto.CompanyName != "Umaa Engineers")
                {
                    if (chkpancard.Checked == true)
                    {
                        if (TxtPan.Text == "")
                        {
                            MessageBox.Show("PAN No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtPan.Focus();
                            return;
                        }
                        else if (TxtTCS.Text == "")
                        {
                            MessageBox.Show("TCS should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtTCS.Focus();
                            return;
                        }
                        else if (TxtTcsLimit.Text == "")
                        {
                            MessageBox.Show("TCSLimit should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtTcsLimit.Focus();
                            return;
                        }
                    }
                }
                if (CmbGst.Text == "Register")
                {
                    if (txtGst.TextLength != 15)
                    {
                        MessageBox.Show("GSTInNo should not less than 15 characters");
                        return;
                    }
                }

                if (TxtCustCode.Text == "" || TxtCustName.Text == "")
                {
                    MessageBox.Show("Customer Name should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustCode.Focus();
                    return;
                }
                if (TxtState.Text == "")
                {
                    MessageBox.Show("State Name should not be Empty");
                    tabControl1.SelectedTab = General;
                    TxtState.Focus();

                    return;

                }
                if (MdlAuto.CompanyName != "Sri Ganeshraam Enterprises")
                {
                    if (TxtBusinessVertical.Text == "")
                    {
                        MessageBox.Show("Business Vertical should not be Empty");
                        tabControl1.SelectedTab = General;
                        TxtBusinessVertical.Focus();

                        return;

                    }
                }
                 if (CmbStatus.Text == "")
                {
                    MessageBox.Show("Customer Status should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustCode.Focus();
                    return;
                }
                 if (TxtCity.Text == "")
                {
                    MessageBox.Show("City should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustCode.Focus();
                    return;
                }
                 if (CmbGst.Text == "")
                {
                    MessageBox.Show("GST Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmbGst.Focus();
                    return;

                }
                //if (txtAccountLedger.Text == "")
                //{
                //    MessageBox.Show("Account Ledger should not be empty");
                //    tabControl1.SelectedTab = Tax;
                //    txtAccountLedger.Focus();
                //    return;
                //}
                 if (txtGst.Text == "" && CmbGst.Text == "Register")
                {
                    MessageBox.Show("GST IN No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtGst.Focus();
                    return;
                }

                //else if (txtArn.Text == "" && CmbGst.Text == "Register")
                //{
                //    MessageBox.Show("ARN No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    txtArn.Focus();
                //    return;
                //}
                //else if (CmbGst.Text == "Register")
                //{
                //    if (cz.Text == "")
                //    {
                //        MessageBox.Show("GST IN No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //        txtGst.Focus();
                //    }
                //    if (txtArn.Text == "")
                //    {
                //        MessageBox.Show("ARN No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //        txtArn.Focus();
                //    }

            //}

            //else if (TxtState.Text == "")
                //{
                //    MessageBox.Show("State should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtCustCode.Focus();
                //}                  
                //else if (TxtTinno.Text == "")
                //{
                //    MessageBox.Show("Tin no should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtCustCode.Focus();
                //}
                //else if (TxtCredit.Text == "")
                //{
                //    MessageBox.Show("Credit should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtCustCode.Focus();
                //}
               
                    if (SW.ValidateForm(this))
                    {

                        for (int i = 0; i < GrdCust.RowCount - 1; i++)
                        {
                            Count = 0;
                            for (int j = 0; j < GrdCust.ColumnCount; j++)
                            {
                                if (Convert.ToString(GrdCust.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdCust.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdCust.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdCust.Rows[i].Cells[j].Value) == "")
                                {
                                    Count++;
                                    if (GrdCust.ColumnCount == Count)
                                    {
                                        MessageBox.Show("Empty Row should not allow", SW.strCompanyName);
                                        GrdCust.Focus();
                                        GrdCust.Rows[i].Cells[0].Selected = true;
                                        GrdCust.CurrentCell = GrdCust.Rows[i].Cells[0];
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
                    SW.SetFunctionalrights("Marketing", "Customer");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    if (MdlAuto.StrAdd == "0")
                    {
                        BtnSubmit.Enabled = false;
                    }
                    else
                    {
                        BtnSubmit.Enabled = true;
                    }
                    SW.SWCntrlsClear(this);
                    GrdCust.Rows.Clear();
                    GridCopy.Rows.Clear();
                    CmbGst.SelectedIndex = -1;
                    txtGst.Clear();
                    txtArn.Clear();
                    TxtETransport.Clear();
                    TxtTransport.Clear();
                    TxtIDName.Clear();
                    TxtDistance.Clear();
                    TxtVehileNo.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    CmbCustomerType.Enabled = true;
                    CmbCustomerType.Focus();
                    ChkBillLock.Checked = false;
                    ChkBillLock.Visible = false;
                    AutoComplete();
                    TxtCustName.Enabled = true;
                    CmbStatus.SelectedIndex = 0;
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
                //TxtSCustomerCode.Clear();
                TxtSCustomerCode.Clear();
                DataTable dt2 = new DataTable();

                dt2 = BL.SelectCustomerMaster("", "FillGrid", "", "","");

                if (dt2.Rows.Count > 0)
                {
                    GridCustomer.DataSource = dt2;
                    SW.SWRowHeaderNocomp(GridCustomer);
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

        private void FillGrid()
        {
            DataTable dt1 = new DataTable();

            dt1 = BL.SelectCustomerMaster("", "FillGrid1", CurrentPageIndex.ToString(), CmbPageSize.Text,"");


            if (dt1.Rows.Count > 0)
            {
                GridCustomer.DataSource = dt1;
                SW.SWRowHeaderNocomp(GridCustomer);
            }
            else
            {
                GridCustomer.DataSource = dt1;
                GridCustomer.Refresh();
            }

            //for(int i=0;i<dt.Rows.Count;i++)
            //{
            //    GridCustomer.Rows.Add();
            //    GridCustomer.Rows[i].Cells[0].Value = dt.Rows[i]["CustomerCode"].ToString();
            //    GridCustomer.Rows[i].Cells[1].Value = dt.Rows[i]["CustomerName"].ToString();
            //}

        }

        private void GridCustomer_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                //SW.SWRowHeaderNo(GridCustomer);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridCustomer_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                //SW.SWRowHeaderNo(GridCustomer);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridCustomer_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                int selectedRow = GridCustomer.Row;
                if (Convert.ToString(GridCustomer[selectedRow, 2]) != "")
                {
                    if (GridCustomer.ColSel == 5)
                    {
                        //FrmCustomer_Activated("", e); 
                        SW.SetFunctionalrights("Marketing", "Customer");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtCustCode.Text = Convert.ToString(GridCustomer[selectedRow, 3]);
                        TxtCustName.Text = Convert.ToString(GridCustomer[selectedRow, 4]);
                        DisplayHeaderTable(FrmView.listvar, "SelectHd");
                        DisplayDtTable(FrmView.listvar, "SelectDt");
                        DisplayDtTable1(FrmView.listvar, "SelectDt1");
                        TbCtrlCustomer.SelectedTab = Add;
                        TxtCustName.Enabled = false;
                        TxtOffAdd.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                        if (MdlAuto.StrUpate == "0")
                        {
                            BtnSubmit.Enabled = false;
                        }
                        else
                        {
                            BtnSubmit.Enabled = true;
                        }

                    }
                    else if (GridCustomer.ColSel == 6)
                    {
                        // FrmCustomer_Activated("", e);
                        SW.SetFunctionalrights("Marketing", "Customer");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        if (SW.ChkReverseData("This Customer", "Tbl_CustItemHd", "CustomerCode", Convert.ToString(GridCustomer[selectedRow, 3]), "", "", "Customer Vs Part Mapping"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectCustomerMaster(Convert.ToString(GridCustomer[selectedRow, 3]), "Delete", "", "","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    AutoComplete();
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void TxtSCustomerCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSCustomerCode, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCustomerCode_Leave(object sender, EventArgs e)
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

        private void TxtSCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void TxtSCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void TxtSCustomerCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCustomerCode.Text != "")
                {
                    dt = BL.SelectCustomerMaster(TxtSCustomerCode.Text, "TextChanged", "", "","");
                    if (dt.Rows.Count > 0)
                    {
                        GridCustomer.DataSource = dt;
                        SW.SWRowHeaderNocomp(GridCustomer);
                        // GridCustomer.Rows.Count = 1;
                        //for(int i=0;i<dt.Rows.Count;i++)
                        // {
                        //     GridCustomer.Rows.Add();
                        //     GridCustomer[i + 1, 1] = dt.Rows[i]["CustomerCode"].ToString();
                        //     GridCustomer[i + 1, 2] = dt.Rows[i]["CustomerName"].ToString();

                        // }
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

        private void txtCommRate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtCommRate.Text, e);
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

        private void TxtOffph_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                string txtValue = "[0123456789-,/\\ +]";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else if ((int)e.KeyChar == 8 || (int)e.KeyChar == 13 )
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
                else if ((int)e.KeyChar == 8 || (int)e.KeyChar == 13 )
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

        private void FrmCustomer_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "Customer", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "Customer", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }

                MdlAuto.StrDelete = "1";
                MdlAuto.StrUpate = "1";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbCustomerType_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbCustomerType.Text == "DEALER")
                {
                    LblDealer.Visible = true;
                    CmbDealerType.Visible = true;
                }
                else
                {
                    LblDealer.Visible = false;
                    CmbDealerType.Visible = false;
                }
                AutoCustomerCode();
                //AutoGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbCustomerType_SelectedValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbCustomerType.Text == "DEALER")
                {
                    LblDealer.Visible = true;
                    CmbDealerType.Visible = true;
                }
                else
                {
                    LblDealer.Visible = false;
                    CmbDealerType.Visible = false;
                }
                AutoCustomerCode();
                //AutoGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbCustomerType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = (char)Keys.None;
        }

        private void txtPricePanelNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Price");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                FrmV.ShowDialog(this);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void txtPricePanelNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Price");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void CboBillLock_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void label200_Enter(object sender, EventArgs e)
        {

        }

        private void label200_Leave(object sender, EventArgs e)
        {

        }

        private void ChkBillLock_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void TxtWareHouse_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdCust_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCust.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCust_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdCust.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEd_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ED");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                FrmV.ShowDialog(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtservicetax_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Service");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtservicetax_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtservicetax_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Service");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void txtservicetax_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdCust.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Service");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsalesper_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Sales");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtsalesper_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Sales");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void txtsalesper_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdCust.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Sales");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbGst_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbGst.Text == "Register")
            {
                Labgst.Visible = true;
                txtGst.Visible = true;
                label27.Visible = true;
                Labarn.Visible = true;
                txtArn.Visible = true;
                label29.Visible = true;
            }
            else
            {
                Labgst.Visible = false;
                txtGst.Visible = false;
                label27.Visible = false;
                Labarn.Visible = false;
                txtArn.Visible = false;
                label29.Visible = false;
            }
        }

        private void txtGst_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtGst_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(TxtPincode.Text, e);
        }

        private void txtArn_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(TxtPincode.Text, e);
        }

        private void CmbGst_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            if (CmbGst.Text == "Register")
            {
                Labgst.Visible = true;
                txtGst.Visible = true;
                label27.Visible = true;
                //Labarn.Visible = true;
                //txtArn.Visible = true;
                //label29.Visible = true;
            }
            else
            {
                txtGst.Clear();
                txtArn.Clear();
                Labgst.Visible = false;
                txtGst.Visible = false;
                label27.Visible = false;
                Labarn.Visible = false;
                txtArn.Visible = false;
                label29.Visible = false;
            }
        }

        private void txtGst_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);

        }

        private void TxtState_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("State");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtState_Enter(object sender, EventArgs e)
        {
            label22.Visible = true;
        }

        private void TxtState_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("State");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void TxtState_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("State");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void TxtState_Leave(object sender, EventArgs e)
        {
            label22.Visible = false;
        }

        private void txtEd_TextChanged(object sender, EventArgs e)
        {

        }

        private void GridCopy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridCopy, 1, 1);
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GridCopy);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridCopy.Rows.Insert(GridCopy.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GridCopy);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridCopy_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridCopy);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtGst_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtGst.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        //if (SW.ChkRepeatData("Tbl_CustomerHt", "GstInNo", txtGst.Text) == false)
                        //{
                        //    txtGst.Text = "";
                        //    txtGst.Focus();
                        //}
                    }
                    else
                    {

                        dt = BL.SelectGST(TxtCustCode.Text, "Customer", txtGst.Text);
                        if (dt.Rows.Count > 0)
                        {
                            //if (Convert.ToDouble(dt.Rows[0]["count"]) > 0)
                            //{
                            //    MessageBox.Show("GSTInNo is already Exist", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            //    txtGst.Text = "";
                            //    txtGst.Focus();
                            //}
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

        private void TxtBusinessVertical_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("BusinessVertical");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void TxtBusinessVertical_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("BusinessVertical");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void TxtBusinessVertical_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("BusinessVertical");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }

        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GridCustomer.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");

                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }
                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }

        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GridCustomer.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GridCustomer.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }

            FillGrid();
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();

        }

        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectCustomerMaster("", "FillGrid", "", "","");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void GridCustomer_Click(object sender, EventArgs e)
        {
            try
            {
                if (GridCustomer.MouseRow > 0)
                {
                    int selectedRow = GridCustomer.Row;
                    if (Convert.ToString(GridCustomer[selectedRow, 2]) != "")
                    {
                        if (GridCustomer.ColSel == 3)
                        {
                            //FrmCustomer_Activated("", e); 
                            SW.SetFunctionalrights("Marketing", "Customer");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            TxtCustCode.Text = Convert.ToString(GridCustomer[selectedRow, 1]);
                            TxtCustName.Text = Convert.ToString(GridCustomer[selectedRow, 2]);
                            DisplayHeaderTable(FrmView.listvar, "SelectHd");
                            DisplayDtTable(FrmView.listvar, "SelectDt");
                            DisplayDtTable1(FrmView.listvar, "SelectDt1");
                            TbCtrlCustomer.SelectedTab = Add;
                            TxtCustName.Enabled = false;
                            TxtOffAdd.Focus();
                            SW.SWFormButtonStatus(this, "Update");
                            if (MdlAuto.StrUpate == "0")
                            {
                                BtnSubmit.Enabled = false;
                            }
                            else
                            {
                                BtnSubmit.Enabled = true;
                            }

                        }
                        else if (GridCustomer.ColSel == 4)
                        {
                            // FrmCustomer_Activated("", e);
                            SW.SetFunctionalrights("Marketing", "Customer");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }

                            if (SW.ChkReverseData("This Customer", "Tbl_CustItemHd", "CustomerCode", Convert.ToString(GridCustomer[selectedRow, 1]), "", "", "Customer Vs Part Mapping"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectCustomerMaster(Convert.ToString(GridCustomer[selectedRow, 1]), "Delete", "", "","");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                        AutoComplete();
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

        private void txtAccountLedger_DoubleClick(object sender, EventArgs e)
        {

        }

        private void txtAccountLedger_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtAccountLedger_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtAccountLedger_DoubleClick_1(object sender, EventArgs e)
        {
            Callsearch("AccountLedger");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
            FrmV.ShowDialog(this);
        }

        private void txtAccountLedger_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text != "")
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("AccountLedger");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            e.Handled = true;
        }

        private void txtAccountLedger_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
            {
                Callsearch("AccountLedger");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                FrmV.ShowDialog(this);
            }
            else
            {
                txtAccountLedger.Clear();
                e.Handled = true;
            }
        }

        private void TxtVehileNo_TextChanged_1(object sender, EventArgs e)
        {

        }

        private void TxtTCS_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TCS");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
            FrmV.ShowDialog(this);
        }

        private void TxtTCS_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text != "")
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("TCS");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            e.Handled = true;
        }

        private void TxtTCS_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
            //{
            //    Callsearch("TCS");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
            //    FrmV.ShowDialog(this);
            //}
            //else
            //{
            //    txtAccountLedger.Clear();
            //    e.Handled = true;
            //}
        }

        private void TxtTcsLimit_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    string txtValue = "[0123456789]";
            //    if (txtValue.Contains(e.KeyChar.ToString()))
            //    {

            //    }
            //    else if ((int)e.KeyChar == 8 || (int)e.KeyChar == 13)
            //    {
            //        e.Handled = false;
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //        MessageBox.Show("Allow Only [0-9]", SW.strCompanyName);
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

        private void TxtPan_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    string txtValue = "[0123456789,A-Z]";
            //    if (txtValue.Contains(e.KeyChar.ToString()))
            //    {

            //    }
            //    else if ((int)e.KeyChar == 8 || (int)e.KeyChar == 13)
            //    {
            //        e.Handled = false;
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //        MessageBox.Show("Allow Only [0-9,A-Z]", SW.strCompanyName);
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

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (chkpancard.Checked == true)
            {
                label40.Visible = true;
                TxtTCS.Visible = true;
                TxtTaxPercentage.Visible = true;
                TxtTcsLimit.Visible = true;
                label42.Visible = true;
                label41.Visible = true;
            }
            else
            {
                label40.Visible = false;
                TxtTCS.Visible = false;
                TxtTaxPercentage.Visible = false;
                TxtTcsLimit.Visible = false;
                label42.Visible = false;
                label41.Visible = false;
            }
        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }



 





        private void TxtState1_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("State1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtState1_Enter_1(object sender, EventArgs e)
        {
            label44.Visible = true;
        }

        private void TxtState1_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("State1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void TxtState1_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("State1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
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

        private void TxtState1_Leave_1(object sender, EventArgs e)
        {
            label44.Visible = false;
        }

        private void TxtCustName_TextChanged(object sender, EventArgs e)
        {

        }

        private void chkbox_CheckedChanged(object sender, EventArgs e)
        {
            if (chktds.Checked == true)
            {
                label45.Visible = true;
                TxtTDS.Visible = true;
                TxtTaxPer.Visible = true;
                TxtTdsLimit.Visible = true;
                label46.Visible = true;
            }
            else
            {
                label45.Visible = false;
                TxtTDS.Visible = false;
                TxtTaxPer.Visible = false;
                TxtTdsLimit.Visible = false;
                label46.Visible = false;
            }
        }

        private void TxtTDS_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TDS");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
            FrmV.ShowDialog(this);
        }

        private void TxtTDS_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text != "")
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("TDS");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Custom");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            e.Handled = true;
        }

        private void chktds_CheckedChanged(object sender, EventArgs e)
        {

            Chk();
        }
        private void Chk()
        {
            if (chktds.Checked == true)
            {
                label45.Visible = true;
                TxtTDS.Visible = true;
                TxtTaxPer.Visible = true;
                label47.Visible = true;
                label46.Visible = true;
                TxtTdsLimit.Visible = true;
            }
            else
            {
                label45.Visible = false;
                TxtTDS.Visible = false;
                TxtTaxPer.Visible = false;
                label47.Visible = false;
                label46.Visible = false;
                TxtTdsLimit.Visible = false;
            }
        }

        private void cmbCusTypes_SelectedIndexChanged(object sender, EventArgs e)
        {
            lblCusType.Text = string.Empty;

            if (cmbCusTypes.Text == "UIN")
            {
                lblCusType.Text = "U";
            }
            else if (cmbCusTypes.Text == "Composition")
            {
                lblCusType.Text = "C";
            }

        }

        private void cmbSupplyType_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

         private void cmbClaimRefundFlag_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            lblClaimFlag.Text = string.Empty;
            if (cmbClaimRefundFlag.Text == "Y")
            {
                lblClaimFlag.Text = "Y";
            }
            if (cmbClaimRefundFlag.Text == "N")
            {
                lblClaimFlag.Text = "N";
            }
        }

         private void cmbSupplyType_SelectedIndexChanged_1(object sender, EventArgs e)
         {
             lblSupplyType.Text = string.Empty;

                 lblSupplyType.Text = cmbSupplyType.Text;
             
         }

         private void cmbSupplyType_KeyPress(object sender, KeyPressEventArgs e)
         {
             e.Handled = true; 
         }

        //private void chktds_CheckedChanged(object sender, EventArgs e)
        //{

        //}

    }       
    
}