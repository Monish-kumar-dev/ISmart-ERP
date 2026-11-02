using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Reflection;
using System.Resources;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Configuration;
using System.Timers;
using System.Reflection;
using System.Resources;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmVendor : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();       
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;
        String UplodeFile = "";
        string FileExtension = "";
        SqlConnection con;
        SqlCommand cmd;
        DataTable PageDt = new DataTable();
        DataTable dt = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate5 = new DataTable();

        Label lblCusType = new Label();
        Label lblSupplyType = new Label();
        Label lblClaimFlag = new Label();

        DataRow DRow5;
        int Count = 0;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        String VendorApprove = ""; 

        public FrmVendor(string PartyCode = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            //FrmVendor_Load("", new EventArgs());


            new FormBorderizer(this.Controls);
            //int CurrentRow = FlexGrdMonthSch.Row;
            //FlexGrdMonthSch[CurrentRow, 10] = "Click";
            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;

             //TbCtrlSupplier.Text
            if (PartyCode != "")
            {
                MdlAuto.Vendor = 1;
            }
            else
            {
                MdlAuto.Vendor = 0;
            }
                

            CmbStatus.Text = "Pending";
            //CmbStatus.Visible = false;
            if (!String.IsNullOrEmpty(PartyCode))
            {
              
                VendorApprove = PartyCode;
                lblap.Visible = true;
                CmbStatus.Visible = true;
                //CmbStatus.Visible = true;
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                //CmbStatus.Visible = true;
                lblap.Visible = true;
                string EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmpName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmpCode);
                string sp = (Convert.ToString(PartyCode));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtPartyCode.Text = Convert.ToString(PartyCode).Substring(sps[0].Length - 5, 5);
                DisplayDtTable(PartyCode,"");
                DisplayHeaderTable(PartyCode,"");
                //DisplayHeaderTable(CmbPartyType.Text, "");
           
                if (BtnSubmit.Text == "&Update")
                {
                    if (CmbStatus.Text == "Approved")
                    {
                        CmbStatus.BackColor = Color.Green;
                        CmbStatus.SelectedItem = false;
                    }
                    else if (CmbStatus.Text == "Not Approved")
                    {
                        CmbStatus.BackColor = Color.OrangeRed;
                    }
                    else if (CmbStatus.Text == "Pending")
                    {
                        CmbStatus.BackColor = Color.Red;
                    }
                }
            }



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

        private void FrmVendor_Load(object sender, EventArgs e)
        {
                new FormBorderizer(this.Controls);
                SW.SWFormColor(this);
                SW.SetFunctionalrights("Purchase", "Vendor Master");
                StrAction = "Save";
                ChkRev.Visible = false;
                label8.Visible = false;
                Color a = ColorTranslator.FromHtml("#E4EEFA");
                TbCtrlVender1.BackColor = a;
                GST.Visible = true;
              //  AutoSupplierCode();
                SW.SWFormButtonStatus(this, "Save");
                if (MdlAuto.StrAdd == "0")
                {
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    BtnSubmit.Enabled = true;
                }

                //AutoSupplierCode();
                GrdSupp1.Rows.Count = 2;
                //GrdSupplier1.Rows.Count = 1;
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectSupplierMaster("", "PartyNameAutoComplete","","","");
                SW.SWSetAutoCompleteTextBox(TxtPartyName, DtSelect);
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
              //  FillGrid("Fill");
                TxtPageNo.Text = "1";
                GrpRivision.Visible = false;
                TxtPartyName.Focus();
                WaterMark();
                SW.SWRowHeaderNocomp(GrdSupp1);
                CmbStatusType.Text = "Active";
                CobTypeConcern.SelectedIndex = 0;
                CobImportVendor.SelectedIndex = 0;
                //CmbPartyType.SelectedIndex = 0;
                CobComType.SelectedIndex = 0;
                CobPayMode.SelectedIndex = 0;
                CobManu.SelectedIndex = 0;
                CobAccTyep.SelectedIndex = 0;
                txtCreatedBy.Text = MdlAuto.StrUserName;
                TxtCreateDt.Text =Convert.ToDateTime(SW.SWDateNow().ToString()).ToString("dd/MM/yyyy");

                CmbStatus.Text = "";
                DtData5.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                DtData5.Columns.Add(new DataColumn("ItemName", typeof(String)));
                DtData5.Columns.Add(new DataColumn("DocNo", typeof(String)));
                DtData5.Columns.Add(new DataColumn("DocName", typeof(String)));
                DtData5.Columns.Add(new DataColumn("DocUpload", typeof(String)));
               
        }
        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
        }


        private void FrmVendor_KeyPress(object sender, KeyPressEventArgs e)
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

        public void Callsearch(string _strOpt)
        {
            SW.ApplicationLog("1/Vendor Details/Callsearch/15");
            switch (_strOpt)
            {
                case "Vendor":
                    SW.SWComSearch("PurchaseCallSearch", "VENDORMASTERVENDOR", "Vendor", "", "", "", "", "", "", "", "", "");
                    break;
                case "State":
                    SW.SWComSearch("PurchaseCallSearch", "VENDORSTATE", "State", "", "", "", "", "", "", "", "", "");
                    break;
                case "TCS":
                   // String date = SW.SWDateNow().ToString("dd/MM/yyyy");
                    SW.SWComSearch("PurchaseCallSearch", "TCS", "TCS", "", "", "", "", "", "", "", "", "");
                    //SW.SWComSearch("select TaxCode,percentage from Tbl_TaxMaster  where TaxGroupName='TCS' and  CONVERT(VARCHAR(10),'" + date + "',103) >= EffectiveFrom", "TCS", "TaxCode", "percentage", this, "", "Tax Code", "Tax %", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "TDS":
                    // String date = SW.SWDateNow().ToString("dd/MM/yyyy");
                    SW.SWComSearch("PurchaseCallSearch", "TDS", "TDS", "", "", "", "", "", "", "", "", "");
                    //SW.SWComSearch("select TaxCode,percentage from Tbl_TaxMaster  where TaxGroupName='TCS' and  CONVERT(VARCHAR(10),'" + date + "',103) >= EffectiveFrom", "TCS", "TaxCode", "percentage", this, "", "Tax Code", "Tax %", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
            SW.ApplicationLog("1/Vendor Details/Callsearch/16");
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            SW.ApplicationLog("1/Vendor Details/ShowRecords/15");
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Vendor":
                    TxtSPartyCode.Text = FrmViewNew.listvar;
                    TxtSPartyCode.ForeColor = Color.Black;
                    break;
                case "State":
                    TxtState.Text = FrmViewNew.ListSubVar;
                    break;
                case "TCS":
                    TxtTCS.Text = FrmViewNew.listvar;
                    TxtTaxPercentage.Text = FrmViewNew.ListSubVar;
                  //  TxtTcsLimit.Text = "5000000 ";
                    break;
                case "TDS":
                    TxtTDS.Text = FrmViewNew.listvar;
                    TxtTaxPer.Text = FrmViewNew.ListSubVar;
                    TxtTDSLimit.Text = "100000000 ";
                    break;
            }
            SW.ApplicationLog("1/Vendor Details/ShowRecords/16");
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
            SW.ApplicationLog("1/Vendor Details/InsertTable/15");
            if (StrAction == "Save")
            {
                CmbStatus.Text = "Pending";
                AutoSupplierCode();
            }
            dt.Rows.Clear();       
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtPartyCode.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PartyCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ContactPerson", typeof(string)));
            DtData.Columns.Add(new DataColumn("Designation", typeof(string)));
            DtData.Columns.Add(new DataColumn("Email", typeof(string)));
            DtData.Columns.Add(new DataColumn("PhoneNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ExtentionNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MobileNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("FaxNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("RevFlag", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevDate", typeof(String)));

            for (int i = 0; i < GrdSupp1.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["RevNo"] = txtCustRev.Text;
                DRow["RevDate"] = txtRevDt.Text;
                DRow["PartyCode"] = Convert.ToString(com);
                DRow["ContactPerson"] = Convert.ToString(GrdSupp1[i+1,1]);
                DRow["Designation"] = Convert.ToString(GrdSupp1[i+1, 2]);
                DRow["Email"] = Convert.ToString(GrdSupp1[i+1, 3]);
                DRow["PhoneNo"] = Convert.ToString(GrdSupp1[i+1, 4]);
                DRow["ExtentionNo"] = Convert.ToString(GrdSupp1[i+1, 5]);
                DRow["MobileNo"] = Convert.ToString(GrdSupp1[i+1, 6]);
                DRow["FaxNo"] = Convert.ToString(GrdSupp1[i+1, 7]);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (dt.Rows.Count == 0)
            {

                string Srevflag = "";
                if (ChkRev.Checked == true)
                {
                    Srevflag = "1";
                }
                else
                {
                    Srevflag = "0";
                }

                string Shrflag = "";
                if (CmbStatus.Text == "Pending")
                {
                    Shrflag = "0";
                }
                else
                {
                    Shrflag = "1";
                }
                if (TxtTcsLimit.Text == "")
                {
                    TxtTcsLimit.Text = "0.00";
                }

                DtAllocate5 = DtData5;
                dt = BL.SupplierMaster(com.ToString(), TxtPartyName.Text, SW.Combobox(CobImportVendor.Text), SW.Combobox(CobTypeConcern.Text), TxtOffAdd.Text, TxtOffAdd1.Text, TxtCity.Text, TxtState.Text, TxtCountry.Text,
                TxtPincode.Text, TxtOffph.Text, TxtFax.Text, TxtBranch.Text, TxtVendor.Text, TxtCredit.Text, TxtFacAdd.Text, TxtFacAdd1.Text,
                TxtCity1.Text, TxtState1.Text, TxtCountry1.Text, TxtPincode1.Text, TxtFacPh.Text, TxtEmail.Text, TxtTaxno.Text, TxtCstno.Text, TxtEccno.Text,
                TxtTinno.Text, TxtCollectorate.Text, SW.Combobox(CobManu.Text),SW.Combobox(CobComType.Text), SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), FlagType, TmpInc, TxtMail.Text, TxtFax1.Text, TxtPan.Text, TxtRange.Text, TxtDivision.Text, txtSerTaxNo.Text, txtMobileNo.Text, txtMobileNo1.Text, txtAreaCode.Text, DtAllocate,SW.Combobox(CmbPartyType.Text), TxtBankName.Text, TxtAccNo.Text, TxtBranchBank.Text, TxtCityBank.Text,SW.Combobox( CobAccTyep.Text), TxtMICRNo.Text, TxtIFSC.Text,
                SW.Combobox( CobPayMode.Text), TxtBeneficiary.Text, TxtCreditli.Text, TxtCreditDays.Text, TxtPriceMonths.Text, Srevflag, txtCustRev.Text,
                txtRevDt.Text, TxtRevRec.Text, CmbGst.Text, txtGst.Text, txtArn.Text, SW.Combobox(CmbStatusType.Text), Shrflag, DtAllocate5,
                SW.Combobox(CMBTCS.Text), TxtTCS.Text, TxtTaxPercentage.Text,
                TxtTcsLimit.Text, SW.Combobox(cmbTDS.Text), TxtTDS.Text, TxtTaxPer.Text, TxtTDSLimit.Text, lblCusType.Text.ToString(), lblClaimFlag.Text.ToString(), cmbSupplyType.Text, txtODistance.Text);


                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    // MessageBox.Show("Q" + " " + Convert.ToString(TxtQuotNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    MessageBox.Show("PartyCode" + " " + com + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    CmbGst.SelectedIndex = -1;
                    CMBTCS.SelectedIndex = -1;
                    cmbTDS.SelectedIndex = -1;
                    txtGst.Clear();
                    txtArn.Clear();
                    SW.SetFunctionalrights("Purchase", "Vendor Master");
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


                    //***Auto Complete
                    DataTable DtSelect = new DataTable();
                    DtSelect = BL.SelectSupplierMaster("", "PartyNameAutoComplete", "", "", "");
                    SW.SWSetAutoCompleteTextBox(TxtPartyName, DtSelect);
                    //
                    GrdSupp1.Rows.Count = 1;

                    //AutoSupplierCode();
                    FillGrid("Fill");

                    if (VendorApprove !="")
                    {
                        this.Refresh();
                        SW.SWFormButtonStatus(this, "Exit");
                        VendorApprove = "";
                        FrmVendorApproval VendorApproval = new FrmVendorApproval();
                        VendorApproval.Dock = DockStyle.None;
                        VendorApproval.Location = new Point(1, 0);
                        VendorApproval.StartPosition = FormStartPosition.CenterParent;
                        VendorApproval.BringToFront();
                        VendorApproval.ShowDialog();
                    }

                    ChkRev.Visible = false;
                    TxtPartyName.Focus();
                    GrdSupp1.Rows.Count = 2;
                    txtCreatedBy.Text = MdlAuto.StrUserName;
                    TxtCreateDt.Text = Convert.ToDateTime(SW.SWDateNow().ToString()).ToString("dd/MM/yyyy");
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
                }
            }
            SW.ApplicationLog("1/Vendor Details/InsertTable/16");
        }                      

        public void DisplayDtTable(String SupplierCode, String Type)
        {
            SW.ApplicationLog("1/Vendor Details/DisplayDtTable/15");
            GrdSupp1.Rows.Count = 1;
            int selectedRow = GrdSupplier1.Row;
            con = SW.SwotConnection();
            con.Open();
            //string PartyCode = Convert.ToString(GrdSupplier1[selectedRow, 1]);
            dt = BL.SelectSupplierMaster(SupplierCode, "SelectDt","","","");
            if (dt.Rows.Count > 0)
            {
                //GrdSupp1.Rows.Count = 1;
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSupp1.Rows.Add();
                  
                 GrdSupp1[i+1,1] = dt.Rows[i]["ContactPerson"].ToString();
                 GrdSupp1[i+1,2] = dt.Rows[i]["Designation"].ToString();
                 GrdSupp1[i+1,3] = dt.Rows[i]["Email"].ToString();
                 GrdSupp1[i+1, 4] = dt.Rows[i]["PhoneNo"].ToString();
                 GrdSupp1[i+1, 5] = dt.Rows[i]["ExtentionNo"].ToString();
                 GrdSupp1[i+1, 6] = dt.Rows[i]["MobileNo"].ToString();
                 GrdSupp1[i+1, 7] = dt.Rows[i]["FaxNo"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdSupp1);
            SW.ApplicationLog("1/Vendor Details/DisplayDtTable/16");
        }

        public void DisplayDtTable1(String ItemCode, String Type)
        {

            DataTable dt = new DataTable();
            GrdFeasibilityRev.RowCount = 1;
            dt = BL.SelectItemDetails(ItemCode, "Update", "", "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdFeasibilityRev.Rows.Add();
                    TxtInnerPartCode.Text = dt.Rows[i]["ItemCode"].ToString();
                    TxtInnerPartName.Text = dt.Rows[i]["ItemName"].ToString();

                    GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    //GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                    //MemoryStream ms = new MemoryStream((byte[])dt.Rows[0]["DocUpload"]);
                    GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                    GrdFeasibilityRev.Rows.Clear();

                }
            }
            SW.SWRowHeaderNo(GrdFeasibilityRev);


        }

        public void DisplayHeaderTable(String SuppCode, String Type)
        {
            SW.ApplicationLog("1/Vendor Details/DisplayHeaderTable/15");
            con = SW.SwotConnection();
            DataTable dt = new DataTable();
            dt = BL.SelectSupplierMaster(SuppCode, "SelectHd","","","");
            if (dt.Rows.Count > 0)
            {
                string r = TxtPartyCode.Text;
                TxtPartyName.Text = dt.Rows[0]["PartyName"].ToString();
                TxtPartyName.Text = dt.Rows[0]["PartyName"].ToString();
                CobImportVendor.Text = dt.Rows[0]["ImportVendor"].ToString();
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
                CmbPartyType.Text = dt.Rows[0]["PartyType"].ToString();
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
                txtCreatedBy.Text = dt.Rows[0]["UserId"].ToString();
                CmbGst.Text = dt.Rows[0]["GstInType"].ToString();
                txtArn.Text = dt.Rows[0]["ArnNo"].ToString();
                txtGst.Text = dt.Rows[0]["GstInNo"].ToString();
                CmbStatusType.Text = dt.Rows[0]["Status"].ToString();

                CMBTCS.Text = dt.Rows[0]["CmbTCSType"].ToString();
                cmbTDS.Text = dt.Rows[0]["CmbTDSType"].ToString();
                TxtTCS.Text = dt.Rows[0]["TCS"].ToString();
                TxtTDS.Text = dt.Rows[0]["TDS"].ToString();
                TxtTaxPercentage.Text = dt.Rows[0]["TCSPer"].ToString();
                TxtTaxPer.Text = dt.Rows[0]["TDSPer"].ToString();

               // TxtTcsLimit.Text = dt.Rows[0]["TCSLimit"].ToString();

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
                    TxtTDSLimit.Text = "0.00";
                }
                else
                {
                    TxtTDSLimit.Text = dt.Rows[0]["TDSLimit"].ToString();
                }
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

                TxtCreateDt.Text = Convert.ToDateTime(dt.Rows[0]["EntryDate"].ToString()).ToString("dd/MM/yyyy");
            }
            SW.ApplicationLog("1/Vendor Details/DisplayHeaderTable/16");
        }
              

        private void AutoSupplierCode()
        {
            if (StrAction == "Save" || StrAction == "Update")
            {               
                string str1;
                string TmpStr;
                con = SW.SwotConnection();
                con.Open();
                str1 = "select MAX(IncNo) INCNO from Tbl_VendorHd";
                cmd = new SqlCommand(str1, con);
                SqlDataReader dr = cmd.ExecuteReader();
                while (dr.Read())
                {
                    TmpStr = dr["INCNO"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String MatNo = "VC" + TmpInc;
                        TxtPartyCode.Text = MatNo.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String MatNo1 = "VC" + TmpInc.ToString();
                        TxtPartyCode.Text = MatNo1.ToString();
                    }
                }
                SW.SwotConnection().Close();                
            }
        }

        private void ChkAddress_CheckedChanged(object sender, EventArgs e)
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




        private void FrmVendor_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.FormClosing(e);
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Vendor Master");
            /*if (VendorApprove == "")
            {
                SW.SWCallSave(this, "EXIT");
            }*/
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



        #region TxtSSupplierCode

        private void TxtSSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            
                Callsearch("Vendor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Vendor");
                FrmV.ShowDialog(this);
          
        }

    
       
        private void TxtSSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Vendor");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Vendor");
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

        private void TxtSSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Vendor");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Vendor");
                    FrmV.ShowDialog(this);
                }
                e.Handled = true;
           
        }

        private void TxtSSupplierCode_TextChanged(object sender, EventArgs e)
        {

            //if (TxtSPartyCode.Text != "")
            //{


            //    FillGrid("Textchanged");
            //}
               //  GrdSupplier1.Rows.Count = 1;
              //  con = SW.SwotConnection();

              //  DataTable dt = new DataTable();
              //  dt = BL.SelectSupplierMaster(TxtSPartyCode.Text, "SelectHd","");
              //  if (dt.Rows.Count > 0)
              //  {
              //      for (int i = 0; i < dt.Rows.Count; i++)
              //      {
              //          GrdSupplier1.Rows.Add();

              //          GrdSupplier1[i + 1, 1] = dt.Rows[i]["PartyCode"].ToString();
              //          GrdSupplier1[i + 1, 2] = dt.Rows[i]["PartyName"].ToString();
              //          //GrdSupplier1[i + 1, 3] = dt.Rows[i]["RevNo"].ToString();

              //          GrdSupplier1[i + 1, 3] = SW.SWGet_MaxName("RevNo", "VendorRev", "PartyCode", dt.Rows[i]["PartyCode"].ToString());
              //      }
              //  }
              //  SW.SWRowHeaderNocomp(GrdSupplier1);
              ////  GrpPage.Visible = false;
            
        }
        #endregion

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }
            if (TxtPartyName.Text == "")
            {
                MessageBox.Show("Party Name should not be Empty");
                TbCtrlVender1.SelectedTab = General;
                TxtPartyName.Focus();
                return;
            }
            if (CmbPartyType.Text == "Select" || CmbPartyType.Text == "")
            {
                MessageBox.Show("Party Type should not be Empty");
                TbCtrlVender1.SelectedTab = General;
                CmbPartyType.Focus();
                return;
            }
            if (TxtState.Text == "")
            {
                MessageBox.Show("State Name should not be Empty");
                TbCtrlSupplier.SelectedTab = General;
                TxtState.Focus();

                return;

            }

            if (TxtCity.Text == "") 
            {
                MessageBox.Show("City should not be Empty");
                TbCtrlVender1.SelectedTab = General;
                TxtCity.Focus();
                return;

            }
            if (MdlAuto.CompanyName != "Umaa Engineers")
            {
                if (CMBTCS.Text == "")
                {
                    MessageBox.Show("TCS Type should not be Empty");
                    TbCtrlVender1.SelectedTab = TaxDetails;
                    CMBTCS.Focus();
                    return;

                }
                if (cmbTDS.Text == "")
                {
                    MessageBox.Show("TDS Type should not be Empty");
                    TbCtrlVender1.SelectedTab = TaxDetails;
                    cmbTDS.Focus();
                    return;

                }
            }
             if (CmbGst.Text == "")
            {
                MessageBox.Show("GST Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                CmbGst.Focus();
                 return;

            }
             if (txtGst.Text == ""&& CmbGst.Text == "Register")
            {
                MessageBox.Show("GST IN No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                txtGst.Focus();
                 return;
            }
            // if (txtArn.Text == ""&& CmbGst.Text == "Register")
            //{
            //    MessageBox.Show("ARN No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            //    txtArn.Focus();
            //     return;
            //}


            if (TxtCity1.Text == "")
            {
                MessageBox.Show("City should not be Empty");
                TbCtrlVender1.SelectedTab= General;
                TxtCity1.Focus();
               
                return;

            }
            if (txtGst.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatData("Tbl_VendorHd", "GstInNo", txtGst.Text) == false)
                    {
                        txtGst.Text = "";
                        txtGst.Focus();
                    }
                }
                else
                {

                    dt = BL.SelectGST(TxtPartyCode.Text, "Vendor", txtGst.Text);
                    if (dt.Rows.Count > 0)
                    {
                        if (Convert.ToDouble(dt.Rows[0]["count"]) > 0)
                        {
                            MessageBox.Show("GSTInNo is already Exist", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            txtGst.Text = "";
                            txtGst.Focus();
                        }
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

            if (ChkRev.Checked == true && TxtRevRec.Text == "")
            {
                MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                TbCtrlVender1.SelectedTab = General;
                TxtRevRec.Focus();
                return;
            }
           
            else
            {
                //if (SW.ValidateForm(this))
                //{
                    {
                        for (int i = 0; i < GrdSupp1.Rows.Count - 1; i++)
                        {
                            Count = 0;
                            for (int j = 0; j < GrdSupp1.Cols.Count; j++)
                            {
                                if (Convert.ToString(GrdSupp1[i, j]) == "" || Convert.ToString(GrdSupp1[i, j]) == "" || Convert.ToString(GrdSupp1[i, j]) == "" || Convert.ToString(GrdSupp1[i, j]) == "")
                                {
                                    Count++;
                                    if (GrdSupp1.Cols.Count == Count)
                                    {
                                        MessageBox.Show("Empty Row should not allow", SW.strCompanyName);
                                        GrdSupp1.Focus();
                                        GrdSupp1[i, 0] = true;
                                        return;
                                    }
                                }
                            }
                        }
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            ComboClear();
                        }

                    }
                }

            }
        //}

        private void BtnCancel_Click(object sender, EventArgs e)
        {
           
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Purchase", "Vendor Master");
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
                    CmbGst.SelectedIndex = -1;
                    txtGst.Clear();
                    txtArn.Clear();   
                    GrdSupp1.Rows.Count=1;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    ChkRev.Visible = false;
                    TxtPartyName.Focus();
                    GrpRivision.Visible = false;
                    GrdSupp1.Rows.Count = 2;
                    ComboClear();
                    txtCreatedBy.Text = MdlAuto.StrUserName;
                    TxtCreateDt.Text = Convert.ToDateTime(SW.SWDateNow().ToString()).ToString("dd/MM/yyyy");
                }
        
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
                TxtSPartyCode.Clear();
                FillGrid("Show");
                WaterMark();
               // GrpPage.Visible = true;
        }

        private void FillGrid( String Event)
        {
            SW.ApplicationLog("1/Vendor Details/FillGrid/15");
            con = SW.SwotConnection();
            DataTable dt = new DataTable();
          
            if (Event == "Fill")
            {
                dt = BL.SelectSupplierMaster("", "Fill", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
            else if (Event == "Textchanged")
            {
                dt = BL.SelectSupplierMaster(TxtSPartyCode.Text, "SelectHd", "","","");

            }
            else if (Event == "Show")
            {
                dt = BL.SelectSupplierMaster("", "Show", "", "", "");
            }

            FillData(dt);        
        }

        private void FillData(DataTable dt)
        {
            SW.ApplicationLog("1/Vendor Details/FillData/15");
            //GrdSupplier1.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdSupplier1.Rows.Add();
                //    GrdSupplier1[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                //    GrdSupplier1[i + 1, 1] = dt.Rows[i]["PartyCode"].ToString();
                //    GrdSupplier1[i + 1, 2] = dt.Rows[i]["PartyName"].ToString();
                //    string rev = SW.SWGet_MaxName("RevNo", "Tbl_VendorRev", "PartyCode", dt.Rows[i]["PartyCode"].ToString());
                //    if (string.IsNullOrEmpty(rev))
                //    {
                //        GrdSupplier1[i + 1, 3] = 0;
                //    }
                //    else
                //    {
                //        GrdSupplier1[i + 1, 3] = SW.SWGet_MaxName("RevNo", "Tbl_VendorRev", "PartyCode", dt.Rows[i]["PartyCode"].ToString());
                //    }
                //}
                GrdSupplier1.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSupplier1);
            }
            else
            {
                GrdSupplier1.DataSource = dt;
                GrdSupplier1.Refresh();
            }
            SW.ApplicationLog("1/Vendor Details/FillData/16");

        }



        private void TbCtrlSupplier_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (MdlAuto.Vendor == 1)
            {
                if (TbCtrlSupplier.SelectedTab.Text == "Edit")
                {
                    TbCtrlSupplier.SelectedTab = Add;
                }
                else if (TbCtrlSupplier.SelectedTab.Text == "Add")
                {
                    TbCtrlSupplier.SelectedTab = Add;
                }
            }
            else
            {

                if (TbCtrlSupplier.SelectedTab.Text == "Add")
                {
                    if (TxtPartyName.Text != "")
                    {
                        ChkRev.Visible = true;
                    }


                }


                if (TbCtrlSupplier.SelectedTab.Text == "Edit")
                {

                    if (GrdSupplier1.Rows.Count > 1)
                    {

                        //GrdSupplier1.Rows.Count = 1;
                        TxtSPartyCode.Clear();
                        FillGrid("Fill");
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = false;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtSPartyCode.Focus();
                        WaterMark();
                    }
                    else
                    {
                        FillGrid("Fill");
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = true;
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        TxtSPartyCode.Focus();
                        WaterMark();
                    }
                }


                else
                {
                    if (StrAction == "Cancel")
                    {

                        if (TxtPartyName.Text != "")
                        {
                            ChkRev.Visible = true;
                        }


                    }

                }
            }
        }
        #region Validation
        private void TxtMail_Validated(object sender, EventArgs e)
        {

            SW.Email(TxtMail.Text);
        }

       

        private void TxtSSupplierCode_Enter(object sender, EventArgs e)
        {
            if (TxtSPartyCode.Text == "Press F1 For Choose")
            {
                TxtSPartyCode.Text = "";
                TxtSPartyCode.ForeColor = Color.Black;
            }             
        }

        private void TxtSSupplierCode_Leave(object sender, EventArgs e)
        {
            if (TxtSPartyCode.Text.Length == 0)
            {
                TxtSPartyCode.Text = "Press F1 For Choose";
                TxtSPartyCode.ForeColor = Color.LightGray;
            }         
        }
        private void TxtCredit_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtCredit.Text), e);
        }

        private void TxtPincode_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtPincode.Text, e);
            SW.PinCode(TxtPincode.Text, e);
            
        }

        private void TxtPincode1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PinCode(TxtPincode1.Text, e);
        }
         private void TxtEmail_Validated(object sender, EventArgs e)
        {
             SW.Email(TxtEmail.Text) ; 
        }
        private void TxtOffph_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.Phone(TxtOffph.Text, e);
        }
        private void txtMobileNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.Phone(txtMobileNo.Text, e);
        }
        private void TxtFax_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.Phone(TxtFax.Text, e);    
        }
        private void TxtFacPh_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.Phone(TxtFacPh.Text, e);     
        }
        private void txtMobileNo1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.Phone(txtMobileNo1.Text, e);     
        }

        private void TxtFax1_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.Phone(TxtFax1.Text, e);   
        }
      
        #endregion
      

        private void TxtPartyName_KeyPress(object sender, KeyPressEventArgs e)
        {
          e.KeyChar = Char.ToUpper(e.KeyChar);

            SW.SpaceValidate(TxtPartyName, e);
            //e.Handled = !char.IsLetter(e.KeyChar) && !char.IsControl(e.KeyChar) && !e.KeyChar.Equals('&') && !e.KeyChar.Equals('-') && !e.KeyChar.Equals(' ') && !e.KeyChar.Equals('.');
            //SW.charValidate(TxtPartyName, e);
        }

        private void revision()
        {
            if (StrAction == "Update")
            {
                GrpRivision.Visible = true;
            }
        }


        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {

             DataTable dtH = new DataTable();
             dtH = BL.SelectSupplierMaster(TxtPartyCode.Text, "ApprovalPending","","","");
            if (dtH.Rows.Count > 0 && ChkRev.Checked == true)
            {
                if (Convert.ToString(dtH.Rows[0]["PartyCount"]) == "1")
                {
                    MessageBox.Show("This Party Is Approval Pending", SW.strCompanyName);
                    ChkRev.Checked = false;
                    return;
                }
            }
            if (ChkRev.Checked == true)
            {
                LblRevNo.Visible = true;
                txtCustRev.Visible = true;
                LblRevDate.Visible = true;
                txtRevDt.Visible = true;
                TxtRevRec.Visible = true;
                LblRevRec.Visible = true;
                LblS3.Visible = true;
                DTP1.Visible = true;
                txtRevDt.Visible = true;
                GrpRivision.Visible = true;
                label8.Visible = true;

                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                SqlCommand cmd = new SqlCommand("Select Max(RevNo) as 'RevNo' From Tbl_VendorRev Where PartyCode='" + TxtPartyCode.Text + "'", con);
                SqlDataReader dr;
                dr = cmd.ExecuteReader();

                while (dr.Read())
                {
                    if (dr["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(dr["RevNo"].ToString());
                        count += 1;
                    }
                }
                txtCustRev.Text = count.ToString();
                dr.Close();
                con.Close();
                txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }

            else
            {
                LblRevNo.Visible = false;
                txtCustRev.Visible = false;
                LblRevDate.Visible = false;
                txtRevDt.Visible = false;
                DTP1.Visible = false;
                txtRevDt.Visible = false;
                TxtRevRec.Visible = false;
                LblRevRec.Visible = false;
                LblS3.Visible = false;
                label8.Visible = false;
            }

        }

        private void GrdSupplier1_Click(object sender, EventArgs e)
        {
              
        }

        #region Paging

        private void BtnPrevious_Click(object sender, EventArgs e)
        {

            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {

            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdSupplier1.Rows.Count != 1)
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

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdSupplier1.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("Fill");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                    TxtPageNo.Text = "1";
                }
            }
        }

 

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectSupplierMaster("", "Show","","","");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }
     

      
      
       
  #endregion

        private void GrdSupp1_Enter(object sender, EventArgs e)
        {
            int Currow=GrdSupp1.RowSel;
           
                    if (StrAction == "Save" || StrAction == "Update")
                    {
                        GrdValidated();
  
                    }
                    LblRowInsert.Visible = true;
                    if (GrdSupp1.Rows.Count > 1)
                    {
                        lblrow.Visible = true;
                    }
                    else
                    {
                        lblrow.Visible = false;
                    }
                
        }

        private void GrdSupp1_Validated(object sender, EventArgs e)
        {

        //    GrdValidated();
            
        }
        #region Grid Validate
        private void GrdValidated()
        {
            int Currow = GrdSupp1.RowSel;
            for (int i = 0; i < GrdSupp1.Rows.Count-1 ; i++)
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" + @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" + @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                if (Convert.ToString(GrdSupp1[i+1, 3]) != "")
                {
                    if (!_EMail.IsMatch(Convert.ToString(GrdSupp1[i + 1, 3])))
                    {
                        MessageBox.Show("Enter Valid E-mail ID", SW.strCompanyName);
                        GrdSupp1[i + 1, 3] = "";
                        return;
                    }
                }
                System.Text.RegularExpressions.Regex PhoneNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                if (Convert.ToString(GrdSupp1[i+1, 4]) != "")
                {

                    if (!PhoneNo.IsMatch(Convert.ToString(GrdSupp1[i+1, 4])))
                    {
                        MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                        GrdSupp1[i+1, 4] = "";
                        return;
                    }

                  
                }
                System.Text.RegularExpressions.Regex ExtentionNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                if (Convert.ToString(GrdSupp1[i+1, 5]) != "")
                {
                    if (!ExtentionNo.IsMatch(Convert.ToString(GrdSupp1[i+1, 5])))
                    {
                        MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                        GrdSupp1[i+1, 5] = "";
                        return;
                    }
                }
                System.Text.RegularExpressions.Regex MobileNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                if (Convert.ToString(GrdSupp1[i+1, 6]) != "")
                {
                    if (!MobileNo.IsMatch(Convert.ToString(GrdSupp1[i+1, 6])))
                    {
                        MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                        GrdSupp1[i+1, 6] = "";
                        return;
                    }
                }


                System.Text.RegularExpressions.Regex FaxNo = new System.Text.RegularExpressions.Regex(@"^([0-9/\\+-]+)$");
                if (Convert.ToString(GrdSupp1[i + 1, 7]) != "")
                {
                    if (!FaxNo.IsMatch(Convert.ToString(GrdSupp1[i + 1, 7])))
                    {
                        MessageBox.Show("Allow Only [0-9-,/\\ +]", SW.strCompanyName);
                        GrdSupp1[i + 1, 7] = "";
                        return;
                    }
                }
            }
        }
        #endregion

        private void GrdSupp1_Leave(object sender, EventArgs e)
        {
             LblRowInsert.Visible = false;
        }

        private void GrdSupp1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdSupp1.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdSupp1);
                    SW.SWRowHeaderNocomp(GrdSupp1);
                }
            }
             if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdSupp1);
                SW.SWRowHeaderNocomp(GrdSupp1);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdSupp1, GrdSupp1.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdSupp1);
            }
           
        }

        private void TxtPartyCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmVendor_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "UserMenuDetailsPurchase", "Parent", "Vendor", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "UserMenuDetailsPurchase", "Parent", "Vendor", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void label10_Click(object sender, EventArgs e)
        {


                 
        }

        private void TxtPartyName_Leave(object sender, EventArgs e)
        {
            SW.TextValidate(TxtPartyName, 3, 200, "PartyName");
            if (StrAction == "Save")
            {
                if (TxtPartyName.Text != "")
                {
                    if (SW.ChkRepeatData("Tbl_VendorHd", "PartyName", TxtPartyName.Text))
                    {

                    }
                    else
                    {
                        TxtPartyName.Clear();
                        TxtPartyName.Focus();
                    }
                   
                }
            }

        }

        private void TxtCity_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtCity, 3,50 , "City");
        }

        private void TxtState_Validating(object sender, CancelEventArgs e)
        {
            SW.TextValidate(TxtState, 3, 50, "State");
        }

        private void TxtCity_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtCity, e);
            SW.charValidate(TxtCity, e);
               
        }

        private void TxtState_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CobImportVendor.Text != "Yes")
            {
                SW.SpaceValidate(TxtState, e);
                SW.charValidate(TxtState, e);
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("State");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Vendor");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            else
            {
                SW.SpaceValidate(TxtState1, e);
                SW.charValidate(TxtState1, e);
            }
        }

        private void TxtCountry_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtCountry, 3, 50, "Country");
        }

        private void TxtCountry_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtCountry, e);
            SW.charValidate(TxtCountry, e);
        }

        private void TxtPincode_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtPincode, 6, 15, "Pincode");
        }

       

        private void TxtOffph_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtOffph, 10, 20, "Office phoneNo");
        }

        private void txtMobileNo_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(txtMobileNo, 10, 20, "MobileNo");
        }

        private void TxtFax_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtFax, 10,20, "FaxNo");
        }

        private void TxtPincode1_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtPincode1, 6, 20, "Pincode");
        }

        private void TxtFacPh_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtFacPh, 10,20, "Factory phoneNo");
        }

        private void txtMobileNo1_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(txtMobileNo1, 10,20, "MobileNo");
        }

        private void TxtFax1_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtFax1, 6,20, "FaxNo");
        }

        private void TxtCity1_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtCity1, 3, 50, "City");
        }

        private void TxtState1_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtState1, 3, 50, "State");
        }

        private void TxtCountry1_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtCountry1, 3, 50, "Country");
        }

        private void TxtCity1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtCity1, e);
            SW.charValidate(TxtCity1, e);
        }

        private void TxtCountry1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtCountry1, e);
            SW.charValidate(TxtCountry1, e);
        }

        private void TxtState1_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                SW.SpaceValidate(TxtState1, e);
                SW.charValidate(TxtState1, e);
            
        }

        private void CobTypeConcern_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPartyType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CobImportVendor_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CobComType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdSupp1_Click(object sender, EventArgs e)
        {

        }

        private void TxtBankName_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtBankName, e);
            SW.charValidate(TxtBankName, e);
        }

        private void TxtBankName_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtBankName, 3, 75, "Bank Name");
        }

        private void TxtAccNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            
            SW.SpaceValidate(TxtAccNo, e);
            SW.SWNumeric(TxtAccNo.Text, e);
        }

        private void TxtAccNo_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtAccNo, 10, 25, "Acc No");
        }

        private void TxtBranchBank_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtBranchBank, e);
            SW.charValidate(TxtBranchBank, e);
        }

        private void TxtBranchBank_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtBranchBank, 3, 75, "BranchOfBank");
        }

        private void TxtCityBank_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtCityBank, e);
            SW.charValidate(TxtCityBank, e);
        }

        private void TxtCityBank_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtCityBank, 3, 25, "CityOfBank");
        }

        private void CobAccTyep_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtMICRNo_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtMICRNo, 6, 25, "MICRNo");
        }

        private void TxtIFSC_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtIFSC, 6, 25, "IFSC NO");
        }

        private void CobPayMode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtBeneficiary_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtBeneficiary, e);
            SW.charValidate(TxtBeneficiary, e);
        }

        private void TxtBeneficiary_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtBeneficiary, 3, 75, "Beneficiary Name");
        }

        private void TxtCreditli_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtCreditli.Text, e);
        }

        private void TxtCreditli_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtCreditli, 3, 25, "Credit limit");
        }

        private void TxtPanNo_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtPanNo, 3, 25, "PAN No");
        }

        private void TxtCreditDays_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtCreditDays.Text, e);
        }

        private void TxtCreditDays_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtCreditDays, 1, 4, "CreditDays");
        }

        private void TxtPriceMonths_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtPriceMonths.Text, e);
        }

        private void TxtPriceMonths_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtPriceMonths, 1, 4, "PriceMonths");
        }

        private void txtSerTaxNo_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(txtSerTaxNo, 3, 25, "ServiceTaxNo");
        }

        private void TxtCstno_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtCstno, 3, 25, "CST No");
        }

        private void TxtTinno_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtTinno, 3, 25, "TIN No");
        }

        private void TxtTaxno_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtTaxno, 3, 25, "TAX No");
        }

        private void TxtPan_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtPan, 3, 25, "PAN No");
        }

        private void TxtEccno_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtEccno, 3, 25, "ECC No");
        }

        private void TxtRange_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtRange, 3, 25, "Range");
        }

        private void TxtDivision_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtDivision, 3, 25, "Division");
        }

        private void txtAreaCode_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(txtAreaCode, 3, 25, "AreaCode");
        }

        private void CobManu_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(CobManu.Text, e);
        }

        private void TxtVendor_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtVendor, 3, 25, "Vendor Code");
        }

        private void TxtCollectorate_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtCollectorate, 3, 25, "Collectorate");
        }

        private void TxtCredit_Validated(object sender, EventArgs e)
        {
          
        }

        private void GrdSupp1_LeaveCell(object sender, EventArgs e)
        {
            GrdValidated();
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

            FillGrid("Fill");
            TxtPageNo_Validated("", e);
            TxtSPartyCode.Focus();
            WaterMark();
        }

        private void ComboClear()
        {
            CobTypeConcern.SelectedIndex = 0;
            CmbPartyType.SelectedIndex = 0;
            CobImportVendor.SelectedIndex = 0;
            CobComType.SelectedIndex = 0;
            CobAccTyep.SelectedIndex = 0;
            CobPayMode.SelectedIndex = 0;
            CobManu.SelectedIndex = 0;
        }

        private void TaxDetails_Click(object sender, EventArgs e)
        {

        }

        private void groupBox10_Enter(object sender, EventArgs e)
        {

        }
        public void C1RowDelete(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if ((GV.Rows.Count - GV.Rows.Fixed) > 1)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    GV.Rows.Remove(GV.RowSel);
                }
                else
                {
                    return;
                }
            }
            else if ((GV.Rows.Count - GV.Rows.Fixed) == 1)
            {
                if (MessageBox.Show("Do you want to Clear the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {

                    GV.Rows.Count = GV.Rows.Fixed;
                    GV.Rows.Count = 1;

                }
                else
                {
                    return;
                }
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (TxtSPartyCode.Text != "Press F1 For Choose")
            {
                FillGrid("Textchanged");
            }
        }
        private void WaterMark()
        {

            TxtSPartyCode.ForeColor = Color.LightGray;
            TxtSPartyCode.Text = "Press F1 For Choose";
            this.TxtSPartyCode.Leave += new System.EventHandler(this.TxtSSupplierCode_Leave);
            this.TxtSPartyCode.Enter += new System.EventHandler(this.TxtSSupplierCode_Enter);
        }

        private void GrdSupplier1_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdSupplier1.MouseRow > 0)
            {
                int selectedRow = GrdSupplier1.Row;
                if (Convert.ToString(GrdSupplier1[selectedRow, 1]) != "")
                {
                    if (GrdSupplier1.ColSel == 4)
                    {
                        SW.ApplicationLog("1/Vendor Details/GrdSupplier1_Click/Update/15");
                        SW.SetFunctionalrights("Purchase", "Vendor Master");
                        StrAction = "Update";
                        revision();
                        BtnSubmit.Text = "&Update";
                        TxtPartyCode.Text = Convert.ToString(GrdSupplier1[selectedRow, 1]);
                        TxtPartyName.Text = Convert.ToString(GrdSupplier1[selectedRow, 2]);
                        DisplayHeaderTable(Convert.ToString(GrdSupplier1[selectedRow, 1]), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdSupplier1[selectedRow, 1]), "SelectDt");
                        TbCtrlSupplier.SelectedTab = Add;
                        TxtPartyName.Focus();
                        if (TxtPartyName.Text != "")
                        {
                            ChkRev.Visible = true;
                        }

                        SW.SWFormButtonStatus(this, "Update");

                        if (MdlAuto.StrUpate == "0")
                        {
                            BtnSubmit.Enabled = false;
                        }
                        else
                        {
                            BtnSubmit.Enabled = true;
                        }

                        GrdSupplier1.Col = 1;
                        SW.ApplicationLog("1/Vendor Details/GrdSupplier1_Click/Update/16");
                    }
                    else if (GrdSupplier1.ColSel == 5)
                    {
                        SW.ApplicationLog("1/Vendor Details/GrdSupplier1_Click/Delete/15");
                        SW.SetFunctionalrights("Purchase", "Vendor Master");
                        GrdSupplier1.Col = 1;
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        if (SW.ChkReverseData("This Vendor Code", "Tbl_VendorApproval", "PartyCode", Convert.ToString(GrdSupplier1[selectedRow, 1]), "", "", "Vendor Approval"))
                        {

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectSupplierMaster(Convert.ToString(GrdSupplier1[selectedRow, 1]), "Delete", MdlAuto.StrUserName, "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    DataTable DtSelect = new DataTable();
                                    DtSelect = BL.SelectSupplierMaster("", "PartyNameAutoComplete", "", "", "");
                                    SW.SWSetAutoCompleteTextBox(TxtPartyName, DtSelect);
                                    FillGrid("Fill");
                                    CmbPageSize.SelectedIndex = 0;
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    if (GrdSupplier1.Rows.Count > 1)
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = false;
                                    }
                                    else
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                FillGrid("Fill");
                            }
                        }
                        SW.ApplicationLog("1/Vendor Details/GrdSupplier1_Click/Delete/16");
                    }
                }
            }
        }

        private void GrdSupp1_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (GrdSupp1.MouseRow > 0 && GrdSupp1.MouseCol > 0)
            {



            }
        }

        private void TxtPartyName_TextChanged(object sender, EventArgs e)
        {
            //foreach (char c in TxtPartyName.Text.ToCharArray())
            //{
            //    if (!char.IsLetter(c) && !char.IsControl(c) && !c.Equals('&') && !c.Equals('-') && !c.Equals(' ') && !c.Equals('.'))
            //    {
            //        MessageBox.Show("Please Enter Alphabets, '&', '-' ,'.'");
            //        TxtPartyName.Clear();
            //        break;
            //    }
            //}
        }

        private void txtGst_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(TxtPincode.Text, e);
        }

        private void txtArn_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(TxtPincode.Text, e);
        }

        private void CmbGst_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbGst.Text == "Register")
            {
                Labgst.Visible = true;
                txtGst.Visible = true;
                label27.Visible = true;
                //Labarn.Visible = true;
                //txtArn.Visible = true;
               
            }
            else
            {
                txtGst.Clear();
                txtArn.Clear();
                Labgst.Visible = false;
                txtGst.Visible = false;
                label27.Visible = false;
                //Labarn.Visible = false;
                //txtArn.Visible = false;
               
            }
        }

        private void txtGst_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void TxtState_DoubleClick(object sender, EventArgs e)
        {
            if (CobImportVendor.Text != "Yes")
            {
                try
                {
                    Callsearch("State");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Vendor");
                    FrmV.ShowDialog(this);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
        }

        private void TxtState_Enter(object sender, EventArgs e)
        {
            label12.Visible = true;
        }

        private void TxtState_Leave(object sender, EventArgs e)
        {

            label12.Visible = false;
        }

        private void TxtState_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CobImportVendor.Text != "Yes")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("State");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Vendor");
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
                        if (SW.ChkRepeatData("Tbl_VendorHd", "GstInNo", txtGst.Text) == false)
                        {
                            txtGst.Text = "";
                            txtGst.Focus();
                        }
                    }
                    else
                    {

                        dt = BL.SelectGST(TxtPartyCode.Text, "Vendor", txtGst.Text);
                        if (dt.Rows.Count > 0)
                        {
                            if (Convert.ToDouble(dt.Rows[0]["count"]) > 0)
                            {
                                MessageBox.Show("GSTInNo is already Exist", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                                txtGst.Text = "";
                                txtGst.Focus();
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

        private void Attachment_Click(object sender, EventArgs e)
        {
            TbCtrlSupplier.Visible = false;
            PnlExcaelUpLoad.Visible = true;
            TxtInnerPartCode.ReadOnly = true;
            TxtInnerPartName.ReadOnly = true;
            GrdFeasibilityRev.RowCount = 1;
            GrdFeasibilityRev.ReadOnly = false;
            GrdFeasibilityRev.Rows.Clear();
            if (BtnAttached.Text == "&Attachment")
            {
                TxtInnerPartCode.Text = TxtPartyCode.Text;
                TxtInnerPartName.Text = TxtPartyName.Text;
                GrdFeasibilityRev.Rows.Clear();
                GrdFeasibilityRev.RowCount = 1;
            }
            if (BtnSubmit.Text == "&Update")
            {
                if (BtnAttached.Text == "&AttachedUpload")
                {
                    GrdFeasibilityRev.RowCount = 1;
                }
                else
                {
                    DisplayEnquiryFeasibility();
                }
            }
        }

        private void DisplayEnquiryFeasibility()
        {

            GrdFeasibilityRev.Rows.Clear();
            dt = BL.SelectSupplierMaster(TxtPartyCode.Text, "Update", "", "","");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdFeasibilityRev.Rows.Add();
                    TxtInnerPartCode.Text = dt.Rows[i]["ItemCode"].ToString();
                    TxtInnerPartName.Text = dt.Rows[i]["ItemName"].ToString();


                    GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdFeasibilityRev);

        }


        private void button3_Click(object sender, EventArgs e)
        {

        }

        private void button4_Click(object sender, EventArgs e)
        {

        }

        private void button4_Click_1(object sender, EventArgs e)
        {
            InnerDataDel(DtData5);
            if (BtnAttached.Text == "&Attachment")
            {
                if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    DisplayEnquiryUpload();
                }
                else if (BtnSubmit.Text == "&Update")
                {
                    DisplayEnquiryFeasibility();
                }
            }
            TbCtrlSupplier.Visible = true;
            groupBox1.Visible = true;
            groupBox2.Visible = true;
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {

                string VntGrnNo;
                VntGrnNo = TxtPartyCode.Text;
                //string CategoryCode =
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        string ItemCode = TxtPartyCode.Text;

                        if ((DtData5.Rows[j - 1]["ItemCode"].ToString() == TxtPartyCode.Text))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayEnquiryUpload()
        {

            for (int i = 0; i < GrdFeasibilityRev.RowCount - 1; i++)
            {
                DRow5 = DtData5.NewRow();
                //int CurrentRow = GrdCustEnq.RowCount;
                TxtInnerPartCode.Text = TxtPartyCode.Text;
                TxtInnerPartName.Text = TxtPartyName.Text;
                DRow5["ItemCode"] = TxtInnerPartCode.Text;
                DRow5["ItemName"] = TxtInnerPartName.Text;


                DRow5["DocNo"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[0].Value);
                DRow5["DocName"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[1].Value);
                if (Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[4].Value) != "")
                {
                    String Path = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[4].Value);
                    string item = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[1].Value);
                    FileCopy(Path, item);
                    //  DRow["DrawingNoPath"] = Convert.ToString(flowgrid.Rows[i].Cells[18].Value);
                    DRow5["DocUpload"] = Convert.ToString(UplodeFile);
                }
                //DRow7["DocUpload"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);

                DtData5.Rows.Add(DRow5);
                DtAllocate5 = DtData5;
            }

            SW.SWRowHeaderNo(GrdFeasibilityRev);
        }

        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Vendor";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Vendor\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    if (File == fileName + "." + sps.Last())
                    {
                        try
                        {
                            System.IO.File.Delete(ExsitFile);
                        }
                        catch (IOException iox)
                        {
                            Console.WriteLine(iox.Message);
                        }
                    }
                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void button3_Click_1(object sender, EventArgs e)
        {
            TbCtrlSupplier.Visible = true;
            PnlExcaelUpLoad.Visible = false;
            TxtInnerPartCode.ReadOnly = true;
            TxtInnerPartName.ReadOnly = true;
            GrdFeasibilityRev.Rows.Clear();
            GrdFeasibilityRev.RowCount = 1;
            GrdFeasibilityRev.ReadOnly = false;
        }

        private void GrdFeasibilityRev_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 2)
            {

                if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        GrdFeasibilityRev.CurrentRow.Cells[4].Value = file;
                        FileExtension = Path.GetExtension(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));


                    }
                }
            }


            else if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 3)
            {

                if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                    }
                    //   }
                }

            }
        }

        



        private void GrdFeasibilityRev_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdFeasibilityRev, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdFeasibilityRev);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdFeasibilityRev.Rows.Insert(GrdFeasibilityRev.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdFeasibilityRev);
                //SW.CopyAndPaste(GrdFeasibilityRev, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTCS_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TCS");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Vendor");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Vendor");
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

        private void TxtTaxPercentage_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtTDS_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TDS");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Vendor");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Vendor");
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

        private void cmbClaimRefundFlag_SelectedIndexChanged(object sender, EventArgs e)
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

        private void cmbSupplyType_SelectedIndexChanged(object sender, EventArgs e)
        {
            lblSupplyType.Text = string.Empty;

            lblSupplyType.Text = cmbSupplyType.Text;
        }

        //private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        //{

        //}

       
        //private void CmbStatus_Click(object sender, EventArgs e)
        //{
        //    allow
        //}

        //private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        //{
        //    CmbStatus.Text = selectedI
        //}

        //private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        //{
        //    CmbStatus.SelectedIndex = 0;
        //}

        //private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        //{
           
        //}
      
    }
}