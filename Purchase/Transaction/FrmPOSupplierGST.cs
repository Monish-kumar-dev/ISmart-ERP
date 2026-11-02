using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmPOSupplierGST : Form
    {
        //Ismart Enterprise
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
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        List<string> ItemList = new List<string>();
        int Count = 0;
        String StrAction, ErrorResult, TmpInc, ShowRecord, Approveditem;
        int _intIncNo;
        private ReportDocument RptOut;
        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "", SupInspNo = "",ApprovedPoPrint = "";
        DataSet DS = new DataSet();
        SqlDataAdapter SDA = new SqlDataAdapter();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataTable DtData7 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable dt = new DataTable();
        DataTable DtDataCom = new DataTable();
        DataTable DtAllocateCom = new DataTable();

        Byte[] Barcode;
        Byte[] Barcode1;
        BarcodeGenerator BG = new BarcodeGenerator();

        Double TCSLimit1 = 0.00, TCSPer = 0.00, TCSAmount = 0.00;
        DataRow DRowCom = null;
        DataRow DRow8;
        String LState = "", VState = "";
        DataRow DRow1 = null;
        String FilePath = "";
        String UplodeFile = "";
        string FileExtension = "";
        // int PageSize = 10;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        string Approve = "";
        string po;
        private int POClose = 16;
        public FrmPOSupplierGST(string PoNo = "")
        {
            InitializeComponent();

            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
            TxtApprovalRemarks.Visible = false;
            lblApprovalRemarks.Visible = false;
            new FormBorderizer(this.Controls);
            txtSLocationCode.ForeColor = Color.Gray;
            txtSLocationCode.Text = "Press F1 For Choose";
            this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
            this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);
            txtSSupplierName.ForeColor = Color.Gray;
            txtSSupplierName.Text = "Press F1 For Choose";
            this.txtSSupplierName.Leave += new System.EventHandler(this.txtSSupplierName_Leave);
            this.txtSSupplierName.Enter += new System.EventHandler(this.txtSSupplierName_Enter);
            TxtSPoNo.ForeColor = Color.Gray;
            TxtSPoNo.Text = "Press F1 For Choose";
            this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
            this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);


            BtnSubmit.Visible = true;
            BtnCancel.Visible = true;
            //CmbOrderType.Enabled = true;
            lblAppStatus.Visible = false;
            CmbStatus.Visible = false;
            lblAppBy.Visible = false;
            TxtApprovedBy.Visible = false;
            //lblAppHelp.Visible = false;
            if (!String.IsNullOrEmpty(PoNo))
            {
                //groupBox3.Enabled = false;
                //groupBox2.Enabled = true;
                //CmbOrderType.Enabled = false;
                Approve = "1";
                string sp = (Convert.ToString(PoNo));
                string[] sps;
                TbCtrlSuppPo.TabPages.Remove(Edit);
                TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_POSupplierHd", "PoNo", PoNo);
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                sps = sp.Split("/".ToCharArray());
                txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                TxtAccYr.Text = sps[1];

                DtData1.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PurIndNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

                DtDataCom.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("DocNo", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("FielPath", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("SINo", typeof(string)));

                DisplayHeaderTable(PoNo);
                DisplayDtTable(PoNo);
                DisplaypoTermsCondition(PoNo);
                DisplayExcelTableCom(PoNo);
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                check();
                SubTotal();
                //lblAppStatus.Visible = true;
                //CmbStatus.Visible = true;
                lblAppBy.Visible = true;
                TxtApprovedBy.Visible = true;
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                TxtApprovedBy.Text = EmployeeName;
                CmbPOType.Text = SW.SWGet_Name("POType", "Tbl_POSupplierHd", "PoNo", PoNo);
               GrdPOSupplier.Cols[12].AllowEditing = true;
                //lblAppHelp.Visible = true;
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
                lblApprovalStatus.Visible = true;
                cmbApprovalStatus.Visible = true;
                TxtApprovalRemarks.Visible = true;
                lblApprovalRemarks.Visible = true;
                TxtRem.Enabled = false;
                ChkPreClose.Enabled = false;
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "" && CmbPOType.Text != "Select")
                {
                    TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtPoDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtPoDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    _intIncNo = SW.SWGetMaxCodeThree("Tbl_POSupplierHd", "Inc_No", "LocationCode", 
                        TxtLocationCode.Text, "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "POType", CmbPOType.Text);

                    TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    if (CmbPOType.Text == "DOMESTIC")
                    {
                        txtPoNo.Text = "PODM" + TmpInc;
                    }
                    else if (CmbPOType.Text == "ASSET")
                    {
                        txtPoNo.Text = "POAS" + TmpInc;
                    }
                    if (CmbPOType.Text == "IMPORT")
                    {
                        txtPoNo.Text = "POIM" + TmpInc;
                        txtCurrencyCode.Focus();
                    }
                    TxtIncPO.Text = TmpInc;
                    TxtAccYr.Text = MdlAuto.StrAccYear;
                }
            }
            if (TxtPreparedByCode.Text.Trim() == "")
            {
                TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
                TxtPreparedByCode.Text = MdlAuto.StrLoginEmployeeCode;
            }
        }

        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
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
            else if (StrAction == "Approve")
            {
                StrFlagtype = "Approve";
                InsertTable1(StrFlagtype);
            }

        }
        private void InsertTable1(string FlagType)
        {
             String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1102");
             if (Approval != "")
             {
                 if (StrAction == "Save")
                 {
                     CodeGen();
                 }
                 StrAction = "Update";
                 String SS = SW.SWGet_Name("Tovalue", "ViwpoValue", "DocNo", "1102");
                 if (Convert.ToDouble(SS) > 0)
                 {
                     InsertTableNew(StrAction);
                 }
                 DataTable DtInsert1 = new DataTable();
                 DataTable DtData1 = new DataTable();
                 DataTable DtAllocate1 = new DataTable();
                 string com1 = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                 DataRow DRow1 = null;
                 DtData1.Columns.Add(new DataColumn("docType", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("docNo", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("docValue", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("reqDateTime", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("remarks", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("isApproved", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("apprDateTime", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("markAsNextLevelApproval", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("ID", typeof(int)));
                 DtData1.Columns.Add(new DataColumn("CC", typeof(string)));
                 DtData1.Columns.Add(new DataColumn("C011_ID", typeof(int)));
                 // FlexGridPurIndNote.Rows.Count = 1;
                 //for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
                 //{
                 String ChkApproved;
                 if (cmbApprovalStatus.SelectedValue.ToString() == "1202")
                 {
                     ChkApproved = "Y";
                 }
                 else
                 {
                     ChkApproved = "N";
                 }
                 if (cmbApprovalStatus.SelectedValue.ToString() == "1203")
                 {
                     ChkApproved = "R";
                 }
                 if (cmbApprovalStatus.SelectedValue.ToString() == "1204")
                 {
                     ChkApproved = "M";
                 }
                 DRow1 = DtData1.NewRow();
                 DRow1["docType"] = "1102";
                 DRow1["docNo"] = com1.ToString();
                 DRow1["docValue"] = TxtNetTotal.Text;
                 DRow1["reqDateTime"] = "";
                 DRow1["remarks"] = "";
                 DRow1["isApproved"] = ChkApproved;
                 DRow1["apprDateTime"] = "";
                 DRow1["markAsNextLevelApproval"] = "";
                 string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1102");
                 //string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1102");

                 if (apprNotificationIDVal == "")
                 {
                     String EmpCode = SW.SWGet_NameTwo("PrimaryEmpcode", "ViwSetupAlternate", "Empcode", MdlAuto.StrLoginEmployeeCode, "docType", "1102");
                     apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", EmpCode, "docType", "1102");

                 }

                // DRow1["ID"] = apprNotificationIDVal;
                 DRow1["ID"] = apprNotificationIDVal;
                 DRow1["CC"] = "";
                 // 1102 - as Supplier PO in C011 Param Details Table
                 DRow1["C011_ID"] = "1102";
                 DtData1.Rows.Add(DRow1);
                 DtAllocate1 = DtData1;

                 //}
                 SqlCommand cmd3;
                 SqlConnection con;
                 con = SW.SwotConnection();
                 con.Open();
                 cmd3 = new SqlCommand("update Tbl_POSupplierHd set ApprovalRemarks='" + TxtApprovalRemarks.Text + "' where PoNo='" + com1.ToString() + "'", con);
                 cmd3.ExecuteNonQuery();
                 con.Close();
                 DtInsert1 = BL.DocApproval(DtAllocate1, FlagType, MdlAuto.StrLoginEmployeeCode);

                 //StrAction = "Update";
                 //InsertTable(StrAction);

                 ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                 if (ErrorResult == "No Error" || ErrorResult == "No Records")
                 {
                     MessageBox.Show("Purchase Order No" + " " + com1 + " " + "" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                     this.Close();
                     DataSet DS = new DataSet();
                     string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                     DS = BL.SelectDOC(s);
                     int row = DS.Tables[0].Rows.Count;
                     if (row > 0)
                     {
                         FrmDocTypeRpt PurchaseNew1 = new FrmDocTypeRpt();
                         PurchaseNew1.Show();
                         PurchaseNew1.BringToFront();
                         //frmMain_Load("", new EventArgs());
                     }
                     GrdPOSupplier.Rows.Count = 1;
                     GrdTaxDetails.Rows.Count = 1;
                     SW.SWCntrlsClear(this);
                     SW.SetFunctionalrights("Purchase", "Purchase Order GST");
                     StrAction = "Save";
                     SW.SWFormButtonStatus(this, "Save");
                     TxtLocationCode.Focus();
                     this.Close();
                 }
                 else
                 {
                     MessageBox.Show("Error Result :" + ErrorResult.ToString());
                 }
             }
             else
             {

                 StrAction = "Update";
                 CmbStatus.Text = "Approved";
                 InsertTable(StrAction);
             }
        }


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "POSupp":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERPOSUPP", "POSupp", MdlAuto.StrAccYear, txtSLocationCode.Text, txtSSupplierName.Text, TxtFrom.Text,TxtTo.Text, CmbStatus.Text, TxtSItemCode.Text, "", "");
                    break;

                case "SLocation":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERSLOCATION", "SLocation", MdlAuto.StrAccYear, TxtSPoNo.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, CmbStatus.Text, TxtSItemCode.Text,"", "");
                    break;
                case "SSupplier":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERSSUPPLIER", "SSupplier", MdlAuto.StrAccYear, txtSLocationCode.Text, TxtSPoNo.Text, TxtFrom.Text, TxtTo.Text, CmbStatus.Text, TxtSItemCode.Text, "", "");
                    break;
                case "Sup":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERSUP", "Sup", "", "", "", "", "", "", "", "", "");
                    break;
                case "PurInd":
                    if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                    {
                        if(ChkSupWMap.Checked==true)
                        {
                            SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERPURIND", "PurInd", "", txtSuppCode.Text, "", "", "", "", "", "", "");
                        }
                        else
                        {
                            SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERPURINDWithoutMap", "PurInd", "", txtSuppCode.Text, "", "", "", "", "", "", "");
                        }

                    }
                    else
                    {
                        SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERPURIND", "PurInd", "", txtSuppCode.Text, "", "", "", "", "", "", "");
                    }
                    break;

                case "InspBy":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERINSPBY", "InspBy", "", "", "", "", "", "", "", "", "");
                    break;
                case "AppBy":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERAPPBY", "AppBy", "", "", "", "", "", "", "", "", "");
                    break;
                case "VendorpoItem":
                    if(CmbType.Text=="Against Internal Order")
                    {
                        SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERVENDORITEMMAPINTWO", "VendorpoItem", CmbPOType.Text, txtSuppCode.Text, TxtPoDate.Text, TxtInternalWoNo.Text, "", "", "", "", "");
                    }
                    else
                    {
                        SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERVENDORITEMMAP", "VendorpoItem", CmbPOType.Text, txtSuppCode.Text, TxtPoDate.Text, "", "", "", "", "", "");
                    }
                    
                    break;

                case "MRPSItems":
                    if(CmbType.Text=="Against Internal Order")
                    {
                        SW.SWComSearch("PurchaseCallSearch", "POMRPInternal", "VendorpoItem", CmbPOType.Text, txtSuppCode.Text, TxtPoDate.Text, TxtInternalWoNo.Text, "", "", "", "", "");
                    }
                    else
                    {
                        SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERMRP", "VendorpoItem", CmbPOType.Text, txtSuppCode.Text, TxtPoDate.Text, "", "", "", "", "", "");
                    }
                    
                    break;
                    
                case "VendorItemMap":
                    if(CmbType.Text=="Against Internal Order")
                    {
                        SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERVENDORITEMMAPINTWO", "VendorItemMap", CmbPOType.Text, txtSuppCode.Text, TxtPoDate.Text, TxtInternalWoNo.Text, "", "", "", "", "");
                    }
                    else
                    {
                        SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERVENDORITEMMAP", "VendorItemMap", CmbPOType.Text, txtSuppCode.Text, TxtPoDate.Text, "", "", "", "", "", "");
                    }
                    
                    break;
                case "Location":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;
                case "Place Of Despatch":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERLOCATION", "Place Of Despatch", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;
                case "InternalWono":
                    SW.SWComSearch("PurchaseCallSearch", "INTERNALWONO", "InternalWono", MdlAuto.StrUserName, TxtLocationCode.Text, "", "", "", "", "", "", "");
                    break;
                case "ExciseTax":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIEREXCISETAX", "ExciseTax", "", "", "", "", "", "", "", "", "");
                    break;
                case "ToLocation":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERTOLOCATION", "ToLocation", "", "", "", "", "", "", "", "", "");
                    break;

                case "SalesTax":

                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERSALESTAX", "SalesTax", CmbSTType.Text, "", "", "", "", "", "", "", "");

                    break;
                case "TermsNew":

                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERTermsNew", "TermsNew", "", "", "", "", "", "", "", "", "");

                    break;
                case "Terms":

                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERTerms", "Terms", CmbSTType.Text, "", "", "", "", "", "", "", "");

                    break;
                case "Currency":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERCURRENCY", "Currency", "", "", "", "", "", "", "", "", "");
                    break;

                case "CommonItem":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERCOMMONITEM", "CommonItem", "", "", "", "", "", "", "", "", "");
                    break;
                case "Department":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERDepartment", "Department", "", "", "", "", "", "", "", "", "");
                    break;
                case "RequestBy":
                    SW.SWComSearch("PurchaseCallSearch", "POSUPPLIERRequestBy", "RequestBy", TxtDepartCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "Item":
                    SW.SWComSearch("PurchaseCallSearch", "ITEMCODE", "Item", MdlAuto.StrAccYear, txtSLocationCode.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, TxtSPoNo.Text, "", "", "");
                    break;

                case "PaymentTerms":
                    SW.SWComSearch("PurchaseCallSearch", "PAYMENTNEW", "PaymentTerms", "", "", "", "", "", "", "", "", "");
                    break;
            }
        }

        private void FrmPurSupplier_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);

            DataTable MainPart = new DataTable();
            // 1002 is C011_ParamDetails - C010_ParamId - Approval Status

            //if (ClassFile.ValidationFlag() == 0) return;

            MainPart = BL.SelectAppSetup("", "Load1", 1002);
            if (MainPart.Rows.Count > 0)
            {
                cmbApprovalStatus.DataSource = MainPart;
                cmbApprovalStatus.ValueMember = "paramDtlID";
                cmbApprovalStatus.DisplayMember = "displayValue";
            }
            if (Approve != "1")
            {

                SW.SWRowHeaderNo(GrdSchedule);
                SW.SWRowHeaderNocomp(GrdPOSupplier);
                SW.SWRowHeaderNocomp(GrdSupplierPO);
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }

                SW.SetFunctionalrights("Purchase", "Purchase Order GST");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //TxtPageNo.Text = "1";
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
             
                DTP5.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
                DTP6.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
                DTP5.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
                DTP6.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
                DTP5.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                //ChkWithSchedule.Enabled = true;
                PnlSchedule.Visible = false;
                ChkPOClose.Visible = false;
                TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                DtData1.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PurIndNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

                DtDataCom.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("DocNo", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("FielPath", typeof(string)));
                DtDataCom.Columns.Add(new DataColumn("SINo", typeof(string)));

                //DtData6.Columns.Add(new DataColumn("PoNo", typeof(string)));
                //DtData6.Columns.Add(new DataColumn("PoDate", typeof(string)));
                //DtData6.Columns.Add(new DataColumn("TermsCondition", typeof(string)));
                //DtData6.Columns.Add(new DataColumn("TermsId", typeof(string)));
                //DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));

                Column checkboxCol = GrdPOSupplier.Cols[POClose];
                checkboxCol.DataType = typeof(Boolean);
                checkboxCol.Width = 75;
                DefaultValue();
                GrdPOSupplier.Rows.Count = 2;
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                CmbPOType.SelectedIndex = 0;
                CmbSTType.SelectedIndex = 0;
                CmbType.SelectedIndex = 0;
                ChkPreClose.Visible = false;
                DataSet DS = new DataSet();
                DS = BL.Purchasesettingscreenselectdt("SelectSupplier", "");
                 int row = DS.Tables[0].Rows.Count;
                 if (row > 0)
                 {
                     if (Convert.ToString(DS.Tables[0].Rows[0]["SupplierSchedule"]) == "1")
                     {
                         //ChkWithSchedule.Checked = true;
                         //ChkWithSchedule.Enabled = false;
                         ChkWithSchedule.Checked = false;
                         ChkWithSchedule.Enabled = true;
                     }
                     else
                     {
                         ChkWithSchedule.Checked = false;
                         ChkWithSchedule.Enabled = true;
                     }
                 }
                 else
                 {
                     ChkWithSchedule.Checked = false;
                     ChkWithSchedule.Enabled = true;
                 }

                 String MRP = SW.SWGet_Name("MRPDetails", "Tbl_PurchaseSettingScreen", "1", "1");
                 if (MRP == "Yes")
                 {
                     Btn_MRP.Visible = true;
                     TxtEffectiveDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                     TxtValidupto.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                     TxtDueDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                     label21.Visible = false;
                     label20.Visible = false;
                     label23.Visible = false;
                     label22.Visible = false;
                     TxtDepartName.Visible = false;
                     TxtDepartCode.Visible = false;
                     TxtReqByCode.Visible = false;
                     TxtRequestBy.Visible = false;
                     TxtDepartName.Text = MdlAuto.StrUserName;
                     TxtRequestBy.Text = MdlAuto.StrUserName;
                 }
                 else
                 {
                     Btn_MRP.Visible = false;
                     label21.Visible = true;
                     label20.Visible = true;
                     label23.Visible = true;
                     label22.Visible = true;
                     TxtDepartName.Visible = true;
                     TxtDepartCode.Visible = true;
                     TxtReqByCode.Visible = true;
                     TxtRequestBy.Visible = true;
                 }
                 
                TxtLocationCode.Focus();
                GrdPOSupplier.Cols[9].Editor = this.textBox1;
                GrdPOSupplier.Cols[11].Editor = this.textBox2;
                GrdPOSupplier.Cols[13].Editor = this.textBox3;
                GrdPOSupplier.Cols[21].Editor = this.textBox4;
                GrdPOSupplier.Cols[18].Editor = this.TxtDis;
                lblRem.Visible = false;
                TxtRem.Visible = false;
                CmbStatus.Text = "Pending";
                CmbPOType.Text = "DOMESTIC";
                button1.Enabled = true;
                AutoComplete();
                if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                {
                    ChkSupWMap.Visible = true;
                }
                else
                {
                    ChkSupWMap.Visible = false;
                }
               
            }

        }

        private void DefaultValue()
        {
            txtExcisetaxCode.Text = "001";
            txtExciseTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtExcisetaxCode.Text);
            txtSaleTaxCode.Text = "001";
            txtSaleTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtSaleTaxCode.Text);
            TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
            TxtPreparedByCode.Text = MdlAuto.StrLoginEmployeeCode;
        }
        private void InsertTableNew(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            if (txtCurrencyCode.Text == "")
            {
                txtCurrencyCode.Text = "INR";
            }
            if (txtExcisetaxCode.Text == "")
            {
                txtExcisetaxCode.Text = "001";
            }
            if (txtSaleTaxCode.Text == "")
            {
                txtSaleTaxCode.Text = "001";
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PurIndNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PurIndDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CommonItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Model", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReqQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("OrdQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccessibleRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccessibleAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("POClose", typeof(string)));
            DtData.Columns.Add(new DataColumn("POCloseDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Purpose", typeof(string)));
            DtData.Columns.Add(new DataColumn("DiscountPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("DiscountAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("PackingPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("PackingAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("FreightPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("FreightAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("GstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("UGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("UGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("NetAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("HsnCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("EffectiveDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ETA", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            Approveditem = "";
            for (int i = 1; i < GrdPOSupplier.Rows.Count; i++)
            {
                String sPoClose = Convert.ToString(GrdPOSupplier[i, 11]);
                String chkPoclose;
                if (sPoClose == "True")
                {
                    chkPoclose = "1";
                }
                else
                {
                    chkPoclose = "0";
                }
                DRow = DtData.NewRow();
                DRow["PoNo"] = Convert.ToString(com);
                DRow["PurIndNo"] = Convert.ToString(GrdPOSupplier[i, 1]);
                if (Convert.ToString(GrdPOSupplier[i, 2]) != "")
                {
                    DRow["PurIndDate"] = (Convert.ToDateTime(GrdPOSupplier[i, 2].ToString()).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow["PurIndDate"] = Convert.ToString(GrdPOSupplier[i, 2]);
                }
                DRow["ItemCode"] = Convert.ToString(GrdPOSupplier[i, 3]);
                DRow["CustomerPartNo"] = Convert.ToString(GrdPOSupplier[i, 5]);
                DRow["CommonItemCode"] = Convert.ToString(GrdPOSupplier[i, 6]);
                DRow["Model"] = Convert.ToString(GrdPOSupplier[i, 8]);
                DRow["ReqQty"] = Convert.ToString(GrdPOSupplier[i, 9]);
                DRow["OrdQty"] = Convert.ToString(GrdPOSupplier[i, 10]);
                DRow["UOM"] = Convert.ToString(GrdPOSupplier[i, 11]);
                DRow["Rate"] = Convert.ToString(GrdPOSupplier[i, 12]);
                DRow["Amount"] = Convert.ToString(GrdPOSupplier[i, 13]);
                DRow["AccessibleRate"] = Convert.ToString(GrdPOSupplier[i, 14]);
                DRow["AccessibleAmount"] = Convert.ToString(GrdPOSupplier[i, 15]);
                DRow["POClose"] = Convert.ToString(chkPoclose);
                //if (Convert.ToString(GrdPOSupplier[i, 16]) != "" && Convert.ToString(GrdPOSupplier[i, 16]) != "01/01/0001")
                //{
                //    DRow["POCloseDate"] = Convert.ToDateTime(GrdPOSupplier[i, 16]).ToString("dd/MM/yyyy");
                //}
                //else
                //{
                //    DRow["POCloseDate"] = "";
                //}
                if (Convert.ToString(GrdPOSupplier[i, 17]) != "")
                {
                    DRow["POCloseDate"] = (Convert.ToDateTime(GrdPOSupplier[i, 17].ToString()).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow["POCloseDate"] = Convert.ToString(GrdPOSupplier[i, 17]);
                }
                DRow["Purpose"] = Convert.ToString(GrdPOSupplier[i, 18]);
                DRow["DiscountPer"] = Convert.ToString(GrdPOSupplier[i, 19]);
                DRow["DiscountAmount"] = Convert.ToString(GrdPOSupplier[i, 20]);
                DRow["TotalAmount"] = Convert.ToString(GrdPOSupplier[i, 21]);


                DRow["PackingPer"] = Convert.ToString(GrdPOSupplier[i, 22]);
                DRow["PackingAmount"] = Convert.ToString(GrdPOSupplier[i, 23]);
                DRow["FreightPer"] = Convert.ToString(GrdPOSupplier[i, 24]);
                DRow["FreightAmount"] = Convert.ToString(GrdPOSupplier[i, 25]);

                DRow["GstPercentage"] = Convert.ToString(GrdPOSupplier[i, 26]);
                DRow["CGstPercentage"] = Convert.ToString(GrdPOSupplier[i, 27]);
                DRow["CGstAmount"] = Convert.ToString(GrdPOSupplier[i, 28]);
                DRow["SGstPercentage"] = Convert.ToString(GrdPOSupplier[i, 29]);
                DRow["SGstAmount"] = Convert.ToString(GrdPOSupplier[i, 30]);
                DRow["IGstPercentage"] = Convert.ToString(GrdPOSupplier[i, 31]);
                DRow["IGstAmount"] = Convert.ToString(GrdPOSupplier[i, 32]);
                DRow["UGstPercentage"] = Convert.ToString(GrdPOSupplier[i, 33]);
                DRow["UGstAmount"] = Convert.ToString(GrdPOSupplier[i, 34]);
                DRow["NetAmount"] = Convert.ToString(GrdPOSupplier[i, 35]);
                DRow["Remarks"] = Convert.ToString(GrdPOSupplier[i, 36]);
                DRow["HsnCode"] = Convert.ToString(GrdPOSupplier[i, 37]);
                DRow["EffectiveDate"] = Convert.ToString(GrdPOSupplier[i, 38]);
                DRow["ETA"] = Convert.ToString(GrdPOSupplier[i, 39]);
                DRow["SINO"] = Convert.ToInt32(i);
                Approveditem = Approveditem + "Item " + " " + i + ":" + " " + Convert.ToString(GrdPOSupplier[i, 3]) + "  " + "----> " + Convert.ToString(GrdPOSupplier[i, 4]) + Environment.NewLine;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String sChkOpenFlag;
            if (ChkOpenPo.Checked == true)
            {
                sChkOpenFlag = "1";
            }
            else
            {
                sChkOpenFlag = "0";
            }
           
            String sChkScheduleFlag;
            if (ChkWithSchedule.Checked == true)
            {
                sChkScheduleFlag = "1";
            }
            else
            {
                sChkScheduleFlag = "0";
            }
            String sChkCloseFlag;
            if (ChkPreClose.Checked == true)
            {
                sChkCloseFlag = "1";
            }
            else
            {
                sChkCloseFlag = "0";
            }
            String RoundAmtWords = "";
            if (TxtRoundAmt.Text != "0.00")
            {
                RoundAmtWords = SW.SWAmtToWord(TxtRoundAmt.Text);
            }
            int CurrentRow = FlxGrdCustItemMap.RowSel;

            String sChkOpenFlagS;
            if (ChkSupWMap.Checked == true)
            {
                sChkOpenFlagS = "1";
            }
            else
            {
                sChkOpenFlagS = "0";
            }
            //for (int j = 1; j < FlxGrdCustItemMap.Rows.Count; j++)
            //{
            //    DRow8 = DtData6.NewRow();
            //    DRow8["PoNo"] = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
            //    DRow8["PoDate"] = TxtPoDate.Text;
            //    DRow8["TermsCondition"] = Convert.ToString(FlxGrdCustItemMap[j, 1]);
            ////    DRow8["TermsId"] = Convert.ToDouble(FlxGrdCustItemMap[j, 2]);
            //    DRow8["SINO"] = Convert.ToInt32(j);
            //    DtData6.Rows.Add(DRow8);
            //    DtAllocate6 = DtData6;
            //}
            DtAllocatesch = DtData1;

            DtAllocate6 = DtData7;

            DtAllocateCom = DtDataCom;
            DtInsert = BL.POSupplierHdGSTNew(com.ToString(), TxtAccYr.Text, TxtPoDate.Text, txtSuppCode.Text, TxtSuppName.Text, TxtSupRefNo.Text, TxtSupRefDt.Text, TxtOurRefNo.Text,
            TxtOurRefDt.Text, sChkOpenFlag, sChkCloseFlag, TxtValidupto.Text, TxtPackFwdPer.Text, TxtPackFwdAmt.Text, txtEdPer.Text, txtEdAmount.Text, TxtCessPer.Text,
            TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text, TxtSTPer.Text, TxtSTAmt.Text, SW.Combobox(CmbSTType.Text), TxtOtherCharges.Text, TxtPaymentTerms.Text,
            SW.Combobox(CmbModeOfDis.Text), TxtDelivery.Text, TxtFreight.Text, TxtInsurance.Text, TxtGrandTotal.Text, TxtNetTotal.Text, TxtRoundAmt.Text, TxtRemarks.Text,
            TxtIncPO.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, RoundAmtWords.ToString(),
            TxtPreparedByCode.Text, TxtAppBy.Text, TxtLocationCode.Text, DtAllocatesch, txtExcisetaxCode.Text, txtSaleTaxCode.Text, SW.Combobox(CmbFreight.Text),
            txtDeliveryCode.Text, SW.Combobox(CmbPOType.Text), txtCurrencyCode.Text, CmbMatType.Text, txtCurrencyValue.Text, sChkScheduleFlag, TxtRem.Text, TxtDiscountAmt.Text, TxtDepartCode.Text, TxtReqByCode.Text, CmbStatus.Text, TxtApprovedBy.Text, TxtDeliveryTerms.Text,
            TxtEffectiveDt.Text, TxtCGST.Text, TxtSGST.Text, TxtIGST.Text, TxtplaceofdespatchCode.Text, CmbType.Text,
            TxtInternalWoNo.Text, TxtDueDate.Text, DtAllocate6, DtAllocateCom, sChkOpenFlagS);
            //TxtCGST.Text, TxtSGST.Text, TxtIGST.Text
            GrdTaxDetails.Rows.Count = 1;

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                PreparedByEmail = "";
                ApprovedByEmail = "";
                RequstedByEmail = "";
                if (TxtPreparedByCode.Text != "")
                {
                    PreparedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtPreparedByCode.Text);
                }

                if (MdlAuto.StrLoginEmployeeCode != "")
                {
                    ApprovedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                }

                if (TxtReqByCode.Text != "")
                {
                    RequstedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtReqByCode.Text);
                }


                MessageBox.Show("PO No" + " " + Convert.ToString(com) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
               
          
 
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void InsertTable(string FlagType)
         {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            if (txtCurrencyCode.Text == "")
            {
                txtCurrencyCode.Text = "INR";
            }
            if (txtExcisetaxCode.Text == "")
            {
                txtExcisetaxCode.Text = "001";
            }
            if (txtSaleTaxCode.Text == "")
            {
                txtSaleTaxCode.Text = "001";
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PurIndNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PurIndDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CommonItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Model", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReqQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("OrdQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccessibleRate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AccessibleAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("POClose", typeof(string)));
            DtData.Columns.Add(new DataColumn("POCloseDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Purpose", typeof(string)));
            DtData.Columns.Add(new DataColumn("DiscountPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("DiscountAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalAmount", typeof(string)));

            DtData.Columns.Add(new DataColumn("PackingPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("PackingAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("FreightPer", typeof(string)));
            DtData.Columns.Add(new DataColumn("FreightAmount", typeof(string)));
           
            DtData.Columns.Add(new DataColumn("GstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("CGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("UGstPercentage", typeof(string)));
            DtData.Columns.Add(new DataColumn("UGstAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("NetAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("HsnCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("EffectiveDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ETA", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            Approveditem = "";
            for (int i = 1; i < GrdPOSupplier.Rows.Count; i++)
            {
                String sPoClose = Convert.ToString(GrdPOSupplier[i, 11]);
                String chkPoclose;
                if (sPoClose == "True")
                {
                    chkPoclose = "1";
                }
                else
                {
                    chkPoclose = "0";
                }
                DRow = DtData.NewRow();
                DRow["PoNo"] = Convert.ToString(com);
                DRow["PurIndNo"] = Convert.ToString(GrdPOSupplier[i, 1]);
                if (Convert.ToString(GrdPOSupplier[i, 2]) != "")
                {
                    DRow["PurIndDate"] = (Convert.ToDateTime(GrdPOSupplier[i, 2].ToString()).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow["PurIndDate"] = Convert.ToString(GrdPOSupplier[i, 2]);
                }
                DRow["ItemCode"] = Convert.ToString(GrdPOSupplier[i, 3]);
                DRow["CustomerPartNo"] = Convert.ToString(GrdPOSupplier[i, 5]);
                DRow["CommonItemCode"] = Convert.ToString(GrdPOSupplier[i, 6]);
                DRow["Model"] = Convert.ToString(GrdPOSupplier[i, 8]);
                DRow["ReqQty"] = Convert.ToString(GrdPOSupplier[i, 9]);
                DRow["OrdQty"] = Convert.ToString(GrdPOSupplier[i, 10]);
                DRow["UOM"] = Convert.ToString(GrdPOSupplier[i, 11]);
                DRow["Rate"] = Convert.ToString(GrdPOSupplier[i, 12]);
                DRow["Amount"] = Convert.ToString(GrdPOSupplier[i, 13]);
                DRow["AccessibleRate"] = Convert.ToString(GrdPOSupplier[i, 14]);
                DRow["AccessibleAmount"] = Convert.ToString(GrdPOSupplier[i, 15]);
                DRow["POClose"] = Convert.ToString(chkPoclose);
     
                if (Convert.ToString(GrdPOSupplier[i, 17]) != "")
                {
                    DRow["POCloseDate"] = (Convert.ToDateTime(GrdPOSupplier[i, 17].ToString()).ToString("dd/MM/yyyy"));
                }
                else
                {
                    DRow["POCloseDate"] = Convert.ToString(GrdPOSupplier[i, 17]);
                }
                DRow["Purpose"] = Convert.ToString(GrdPOSupplier[i, 18]);
                DRow["DiscountPer"] = Convert.ToString(GrdPOSupplier[i, 19]);
                DRow["DiscountAmount"] = Convert.ToString(GrdPOSupplier[i, 20]);
                DRow["TotalAmount"] = Convert.ToString(GrdPOSupplier[i, 21]);                
                DRow["PackingPer"] = Convert.ToString(GrdPOSupplier[i, 22]);
                DRow["PackingAmount"] = Convert.ToString(GrdPOSupplier[i, 23]);
                DRow["FreightPer"] = Convert.ToString(GrdPOSupplier[i, 24]);
                DRow["FreightAmount"] = Convert.ToString(GrdPOSupplier[i, 25]);
                DRow["GstPercentage"] = Convert.ToString(GrdPOSupplier[i, 26]);
                DRow["CGstPercentage"] = Convert.ToString(GrdPOSupplier[i, 27]);
                DRow["CGstAmount"] = Convert.ToString(GrdPOSupplier[i, 28]);
                DRow["SGstPercentage"] = Convert.ToString(GrdPOSupplier[i, 29]);
                DRow["SGstAmount"] = Convert.ToString(GrdPOSupplier[i, 30]);
                DRow["IGstPercentage"] = Convert.ToString(GrdPOSupplier[i, 31]);
                DRow["IGstAmount"] = Convert.ToString(GrdPOSupplier[i, 32]);
                DRow["UGstPercentage"] = Convert.ToString(GrdPOSupplier[i, 33]);
                DRow["UGstAmount"] = Convert.ToString(GrdPOSupplier[i, 34]);
                DRow["NetAmount"] = Convert.ToString(GrdPOSupplier[i, 35]);   
                DRow["Remarks"] = Convert.ToString(GrdPOSupplier[i, 36]);
                DRow["HsnCode"] = Convert.ToString(GrdPOSupplier[i, 37]);
                DRow["EffectiveDate"] = Convert.ToString(GrdPOSupplier[i, 38]);
                DRow["ETA"] = Convert.ToString(GrdPOSupplier[i, 39]); 
                DRow["SINO"] = Convert.ToInt32(i);
                Approveditem = Approveditem + "Item " + " " + i + ":" + " " + Convert.ToString(GrdPOSupplier[i, 3]) + "  " + "----> " + Convert.ToString(GrdPOSupplier[i, 4]) + Environment.NewLine;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String SSupplierWPOMAP;
            if (ChkSupWMap.Checked == true)
            {
                SSupplierWPOMAP = "1";
            }
            else
            {
                SSupplierWPOMAP = "0";
            }

            String sChkOpenFlag;
            if (ChkOpenPo.Checked == true)
            {
                sChkOpenFlag = "1";
            }
            else
            {
                sChkOpenFlag = "0";
            }
            String sChkScheduleFlag;
            if (ChkWithSchedule.Checked == true)
            {
                sChkScheduleFlag = "1";
            }
            else
            {
                sChkScheduleFlag = "0";
            }
            String sChkCloseFlag;
            if (ChkPreClose.Checked == true)
            {
                sChkCloseFlag = "1";
            }
            else
            {
                sChkCloseFlag = "0";
            }
            String RoundAmtWords = "";
            if (TxtRoundAmt.Text != "0.00")
            {
                RoundAmtWords = SW.SWAmtToWord(TxtRoundAmt.Text);
            }
            int CurrentRow = FlxGrdCustItemMap.RowSel;

            if (txtTcsAmount.Text == "")
            {
                txtTcsAmount.Text = "0.00";
            }
            
            //for (int j = 1; j < FlxGrdCustItemMap.Rows.Count; j++)
            //{
            //    DRow8 = DtData6.NewRow();
            //    DRow8["PoNo"] = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
            //    DRow8["PoDate"] = TxtPoDate.Text;
            //    DRow8["TermsCondition"] = Convert.ToString(FlxGrdCustItemMap[j, 1]);
            ////    DRow8["TermsId"] = Convert.ToDouble(FlxGrdCustItemMap[j, 2]);
            //    DRow8["SINO"] = Convert.ToInt32(j);
            //    DtData6.Rows.Add(DRow8);
            //    DtAllocate6 = DtData6;
            //}
            DtAllocatesch = DtData1;

            DtAllocate6 = DtData7;

            DtAllocateCom = DtDataCom;
            DtInsert = BL.POSupplierHdGST(com.ToString(), TxtAccYr.Text, TxtPoDate.Text, txtSuppCode.Text, TxtSuppName.Text, TxtSupRefNo.Text, TxtSupRefDt.Text, TxtOurRefNo.Text,
            TxtOurRefDt.Text, sChkOpenFlag, sChkCloseFlag, TxtValidupto.Text, TxtPackFwdPer.Text, TxtPackFwdAmt.Text, txtEdPer.Text, txtEdAmount.Text, TxtCessPer.Text,
            TxtCessAmt.Text, TxtShCessPer.Text, TxtShCessAmt.Text, TxtSTPer.Text, TxtSTAmt.Text, SW.Combobox(CmbSTType.Text), TxtOtherCharges.Text, TxtPaymentTerms.Text,
            SW.Combobox(CmbModeOfDis.Text), TxtDelivery.Text, TxtFreight.Text, TxtInsurance.Text, TxtGrandTotal.Text, TxtNetTotal.Text, TxtRoundAmt.Text, TxtRemarks.Text,
            TxtIncPO.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, RoundAmtWords.ToString(),
            TxtPreparedByCode.Text, TxtAppBy.Text, TxtLocationCode.Text, DtAllocatesch, txtExcisetaxCode.Text, txtSaleTaxCode.Text, SW.Combobox(CmbFreight.Text),
            txtDeliveryCode.Text, SW.Combobox(CmbPOType.Text), txtCurrencyCode.Text, CmbMatType.Text, txtCurrencyValue.Text, sChkScheduleFlag, TxtRem.Text, TxtDiscountAmt.Text, TxtDepartCode.Text, TxtReqByCode.Text, CmbStatus.Text, TxtApprovedBy.Text, TxtDeliveryTerms.Text,
            TxtEffectiveDt.Text, TxtCGST.Text, TxtSGST.Text, TxtIGST.Text, TxtplaceofdespatchCode.Text, CmbType.Text, TxtInternalWoNo.Text, TxtDueDate.Text,
            DtAllocate6, DtAllocateCom, SSupplierWPOMAP, txtTCSPer.Text, txtTcsAmount.Text);
            //TxtCGST.Text, TxtSGST.Text, TxtIGST.Text
            GrdTaxDetails.Rows.Count = 1;



            //////////////////

            
           

            //for (int i = 0; i < GrdPOSupplier.Rows.Count  ; i++)
            //{

            
                string name = "PoNo:";
                string name1 = "PoDate:";
                string name2 = "Qty:";
                string name3 = "Amount:";

                double ExpQty = 0;
                decimal colsum = 0;


               //ExpQty += Convert.ToDouble(GrdPOSupplier[i + 1, 10]) ; // Convert.ToDouble(Convert.ToString(GrdPOSupplier[i, 10]));



                string qty = SW.SWGet_SumQty("ordqty", "Tbl_POSupplierdt", "pono", com.ToString());

                String strQRcode = (name + com.ToString() + '\n' + name1 + TxtPoDate.Text + '\n' + name2 + qty + '\n' + name3 + TxtRoundAmt.Text);



                Barcode = BG.Encode(strQRcode, pictureBox1.Height + 500, pictureBox1.Width + 500, "QR", pictureBox1);


                SqlConnection con = SW.SwotConnection();
                con.Open();
                string SQL;


                SQL = "Update tbl_posupplierhd Set QR = @Image Where PoNo ='" + com.ToString() + "' ";




                SqlCommand cmd1 = new SqlCommand(SQL, con);
                cmd1.Parameters.Add("@Image", SqlDbType.VarBinary, Barcode == null ? -1 : Barcode.Length).Value = Barcode ?? (object)DBNull.Value;
             //   cmd1.Parameters.Add("@Image2", SqlDbType.VarBinary, Barcode1 == null ? -1 : Barcode1.Length).Value = Barcode1 ?? (object)DBNull.Value;
                cmd1.ExecuteNonQuery();
                con.Close();
           // }




            ///////////////

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                PreparedByEmail = "";
                ApprovedByEmail = "";
                RequstedByEmail = "";
                if (TxtPreparedByCode.Text != "")
                {
                    PreparedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtPreparedByCode.Text);
                }

                if (MdlAuto.StrLoginEmployeeCode != "")
                {
                    ApprovedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode",MdlAuto.StrLoginEmployeeCode);
                }
               
                if (TxtReqByCode.Text != "")
                {
                    RequstedByEmail = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", TxtReqByCode.Text);
                }

               
                MessageBox.Show("PO No" + " " + Convert.ToString(com) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                ApprovedPoPrint = SW.SWGet_Name("ApprovedPoPrint", "Tbl_PurchaseSettingScreen", "ApprovedPoPrint", "Yes");
                String PONOApproved = SW.SWGet_Name("Status", "Tbl_POSupplierHd", "PoNo", Convert.ToString(com));
                String Approvepo = SW.SWGet_Name("PoPrint", "Tbl_PurchaseSettingScreen", "PoPrint", "No");
                if (ApprovedPoPrint == "Yes")
                {
                    if (Approvepo != "No")
                    {
                        if (PONOApproved == "Approved")
                        {
                            if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", Convert.ToString(com));
                                if (TermsId != "" && TermsId != "0")
                                {
                                    FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoTransTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + com + "')", "Bt", "", "", 0, "");
                                    frmrep1.Show();
                                }
                                else
                                {
                                    FrmRptView frmrep = new FrmRptView("Reports//SuppPoTrans.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + com + "')", "Bt", "", "", 0, "");
                                    frmrep.Show();
                                }
                                //FrmRptView Report2 = new FrmRptView("Reports//SuppPoTrans3.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + com + "')", "Bt", "", "", 0, "");
                                //Report2.Show();
                            }
                        }
                        else
                        {
                        }
                    }
                }
                else
                {
                    if (Approvepo != "No")
                    {
                        if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", Convert.ToString(com));
                            if (TermsId != "" && TermsId != "0")
                            {
                                FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoTransTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + com + "')", "Bt", "", "", 0, "");
                                frmrep1.Show();
                            }
                            else
                            {
                                FrmRptView frmrep = new FrmRptView("Reports//SuppPoTrans.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + com + "')", "Bt", "", "", 0, "");
                                frmrep.Show();
                            }
                            //FrmRptView Report2 = new FrmRptView("Reports//SuppPoTrans3.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + com + "')", "Bt", "", "", 0, "");
                            //Report2.Show();
                        }
                        else
                        {
                        }
                    }
                }
                if ((BtnSubmit.Text == "&Update" || BtnSubmit.Text == "&Approve"))
                {
                    if (CmbStatus.Text != "Pending")
                    {
                        this.Refresh();
                        this.Close();
                        FrmPurchaseOrderApproval WorkOrderAmdApp = new FrmPurchaseOrderApproval();
                        WorkOrderAmdApp.Dock = DockStyle.None;
                        WorkOrderAmdApp.Location = new Point(1, 0);
                        WorkOrderAmdApp.StartPosition = FormStartPosition.CenterParent;
                        WorkOrderAmdApp.BringToFront();
                        WorkOrderAmdApp.Show();

                    }
                }
                if (ChkReverseData("", "Tbl_MailProcess ", "TransactionName", "Purchase Order GST", "", "", ""))
                {
                    if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        LoadReport();
                    }
                }
                ClearData();
                SW.SetFunctionalrights("Purchase", "Purchase Order GST");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                AutoComplete();
                String MRP = SW.SWGet_Name("MRPDetails", "Tbl_PurchaseSettingScreen", "1", "1");
                if (MRP == "Yes")
                {
                    Btn_MRP.Visible = true;
                    TxtEffectiveDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtValidupto.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    TxtDueDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    label21.Visible = false;
                    label20.Visible = false;
                    label23.Visible = false;
                    label22.Visible = false;
                    TxtDepartName.Visible = false;
                    TxtDepartCode.Visible = false;
                    TxtReqByCode.Visible = false;
                    TxtRequestBy.Visible = false;
                    TxtDepartName.Text = MdlAuto.StrUserName;
                    TxtRequestBy.Text = MdlAuto.StrUserName;
                }
                else
                {
                    Btn_MRP.Visible = false;
                    label21.Visible = true;
                    label20.Visible = true;
                    label23.Visible = true;
                    label22.Visible = true;
                    TxtDepartName.Visible = true;
                    TxtDepartCode.Visible = true;
                    TxtReqByCode.Visible = true;
                    TxtRequestBy.Visible = true;
                }
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void ClearData()
        {
            GrdPOSupplier.Rows.Count = 1;
            GrdPOSupplier.Rows.Count = 2;
            GrdSchedule.Rows.Clear();
            DtData1.Rows.Clear();
            DtData7.Rows.Clear();
            DtDataCom.Rows.Clear();
            CmbFreight.SelectedIndex = 0;
            CmbModeOfDis.SelectedIndex = 0;
            CmbPOType.SelectedIndex = 0;
            CmbSTType.SelectedIndex = 0;
            CmbType.SelectedIndex = 0;
            CmbMatType.Items.Clear();
            SW.SWCntrlsClear(this);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtLocationCode.Focus();
            PnlSchedule.Visible = false;
            ChkPreClose.Checked = false;
            ChkPreClose.Visible = false;
            lblRem.Visible = false;
            TxtRem.Visible = false;
            /// FillGrid();
            TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //ChkWithSchedule.Enabled = true;
            CmbPOType.Enabled = true;
            CmbType.Enabled = true;
            ChkPOClose.Visible = false;
            DefaultValue();
            GrdPOSupplier.Cols[11].AllowEditing = false;
            Datetime.CustomFormat = "";
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "POSupp":
                    TxtSPoNo.Text = FrmViewNew.listvar;
                    TxtSPoNo.ForeColor = Color.Black;
                    break;
                case "VendorpoItem":
                    TxtPartScode.Text = FrmViewNew.listvar;
                    break;

                case "SSupplier":
                    txtSSupplierName.Text = FrmViewNew.listvar;
                    TxtSSuppCode.Text = FrmViewNew.ListSubVar;
                    txtSSupplierName.ForeColor = Color.Black;
                    break;

                case "InternalWono":
                    //String S1 = SW.SWGet_Name("InternalWono", "T001_ToolBomHD", "InternalWono", FrmViewNew.listvar);
                    //if (S1 != "")
                    //{
                    //    String S = SW.SWGet_Name("InternalWono", "InternalWopopnd", "InternalWono", FrmViewNew.listvar);
                    //    if (S != "")
                    //    {
                            TxtInternalWoNo.Text = FrmViewNew.listvar;
                    //    }
                    //    else
                    //    {
                    //        MessageBox.Show("For this Internal Wono :" + FrmViewNew.listvar + " has no pending");
                    //        return;
                    //    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("For this Internal Wono :" + FrmViewNew.listvar + " has no Tool BOM");
                    //    return;
                    //}
                    break;

                case "SLocation":
                    txtSLocationCode.Text = FrmViewNew.listvar;
                    txtSLocationName.Text = FrmViewNew.ListSubVar;
                    txtSLocationCode.ForeColor = Color.Black;
                    break;
                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    TxtplaceofdespatchCode.Text = FrmViewNew.listvar;
                    TxtplaceofdespatchName.Text = FrmViewNew.ListSubVar;
                   
                    txtDeliveryCode.Text = FrmViewNew.listvar;
                    //TxtDelivery.Text = FrmViewNew.ListSubVar;
                   
                    
                    ChkPOClose.Visible = false;
                     LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                      if (txtSuppCode.Text != "")
                          {
                          VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                            }
                    CmbPOType.Focus();
                    break;
                case "Place Of Despatch":
                    TxtplaceofdespatchCode.Text = FrmViewNew.listvar;
                    TxtplaceofdespatchName.Text = FrmViewNew.ListSubVar;
                    txtSLocationCode.ForeColor = Color.Black;
                    break;

                case "ToLocation":
                    txtDeliveryCode.Text = FrmViewNew.listvar;
                    TxtDelivery.Text = FrmViewNew.ListSubVar;
                    break;

                case "Currency":
                    txtCurrencyCode.Text = FrmViewNew.listvar;
                    txtCurrencyName.Text = FrmViewNew.ListSubVar;
                    txtCurrencyValue.Focus();
                    break;

                case "Department":
                    TxtDepartCode.Text = FrmViewNew.listvar;
                    TxtDepartName.Text = FrmViewNew.ListSubVar;
                    break;
                case "RequestBy":
                    TxtReqByCode.Text = FrmViewNew.listvar;
                    TxtRequestBy.Text = FrmViewNew.ListSubVar;

                    break;
                case "Sup":

                    //txtSuppCode.Text = FrmViewNew.listvar;
                    //TxtSuppName.Text = FrmViewNew.ListSubVar;


                    ////DataSet DS = new DataSet();
                    ////SqlDataAdapter SDA = new SqlDataAdapter();
                    ////SDA = new SqlDataAdapter("Select CreditDay,Ed,Cess,ShCess,TaxType,Tax from Tbl_SupplierHd where SuppCode='" + FrmViewNew.listvar + "'", con);
                    ////SDA.Fill(DS, "Tbl_SupplierHd");
                    ////int row = DS.Tables[0].Rows.Count-1;
                    ////if (DS.Tables[0].Rows.Count > 0)
                    ////{
                    ////    TxtPaymentTerms.Text = DS.Tables[0].Rows[row].ItemArray[0].ToString();
                    ////    txtEdPer.Text = DS.Tables[0].Rows[row].ItemArray[1].ToString();
                    ////    TxtCessPer.Text = DS.Tables[0].Rows[row].ItemArray[2].ToString();
                    ////    TxtShCessPer.Text = DS.Tables[0].Rows[row].ItemArray[3].ToString();
                    ////    CmbTaxType.Text = DS.Tables[0].Rows[row].ItemArray[4].ToString();
                    ////    TxtSTPer.Text = DS.Tables[0].Rows[row].ItemArray[5].ToString();
                    ////}     
                    //GrdPOSupplier.Rows.Count = 1;
                    //GrdPOSupplier.Rows.Count = 2;
                    //DtData1.Rows.Clear();
                    //TxtSupRefNo.Focus();
                    //button1.Enabled = true;
                    //break;
                    //  txtSuppCode.Text = FrmViewNew.listvar;
                    //string a = SW.SWGet_Name("ChkSinglePo", "Tbl_SettingScreenNew", "PONO", FrmViewNew.listvar);
                    //if (a == "1")
                    //{
                    //    MessageBox.Show("This Supplier Code Already Moved Single PO Update the SCAmdment");
                    //    button1.Enabled = false;
                    //    txtSuppCode.Clear();
                    //    TxtSuppName.Clear();
                    //    //return;
                       
                    //}
                    //else
                    //{
                    //    txtSuppCode.Text = FrmViewNew.listvar;
                    //    TxtSuppName.Text = FrmViewNew.ListSubVar;
                    //    GrdPOSupplier.Rows.Count = 1;
                    //    GrdPOSupplier.Rows.Count = 2;
                    //    DtData1.Rows.Clear();
                    //    TxtSupRefNo.Focus();
                    //    button1.Enabled = true;
                    //}

                    //break;
                      //txtSuppCode.Text = FrmViewNew.listvar;
                   // string a1 = SW.SWGet_Name("PartyType", "Tbl_VendorHd", "SupCode", txtSuppCode.Text);
                     
                    string a = SW.SWGet_Name("Flag", "Tbl_SettingScreen", "Type", "Single Po For Single Vendor Supplier/SubContractor");
                    if (a == "1")
                    {
                        DataTable dt1 = new DataTable();
                        txtSuppCode.Text = FrmViewNew.listvar;
                        dt1 = BL.POSupplierSelect("ChkSinglePo",TxtLocationCode.Text,"", txtSuppCode.Text, "", "", MdlAuto.StrAccYear, "", "", "", "","");
                        if (dt1.Rows.Count > 0)
                        {
                            MessageBox.Show("This Vendor Code Already Moved Single PO Please Update the SupplierPoAmd");
                            button1.Enabled = false;
                            txtSuppCode.Clear();
                            TxtSuppName.Clear();
                        }
                        else
                        {
                            txtSuppCode.Text = FrmViewNew.listvar;
                            TxtSuppName.Text = FrmViewNew.ListSubVar;
                        }
                    }
                    else
                    {
                        txtSuppCode.Text = FrmViewNew.listvar;
                        TxtSuppName.Text = FrmViewNew.ListSubVar;
                        GrdPOSupplier.Rows.Count = 1;
                        GrdPOSupplier.Rows.Count = 2;
                        DtData1.Rows.Clear();
                        TxtSupRefNo.Focus();
                        button1.Enabled = true;
                    }
                    //if (MdlAuto.CompanyName != "Umaa Engineers")
                    //{
                    //    String TaxCode = "", TaxType = "";
                    //    TaxType = SW.SWGet_Name("CmbTCSType", "Tbl_VendorHd", "PartyCode", FrmViewNew.listvar);
                    //    TaxCode = SW.SWGet_Name("TCS", "Tbl_VendorHd", "PartyCode", FrmViewNew.listvar);
                    //    if (Convert.ToString(TaxType) == "")
                    //    {
                    //        if (MessageBox.Show("TCS Limit Is Not Updated In Vendor Master..Do You Want To Proceed?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //        {

                    //        }
                    //        else
                    //        {
                    //            FrmVendor Vendor = new FrmVendor();
                    //            //splitContainer1.Panel2.Controls.Clear();
                    //            Vendor.TopLevel = false;
                    //            //Vendor.Parent = this.splitContainer1.Panel2;
                    //            Vendor.Dock = DockStyle.None;
                    //            //splitContainer1.Panel2.Controls.Add(Vendor);
                    //            //Vendor.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(Vendor.Width)) / 2), 0);
                    //            Vendor.WindowState = FormWindowState.Normal;
                    //            Vendor.StartPosition = FormStartPosition.CenterParent;
                    //            Vendor.Show();
                    //            Vendor.BringToFront();
                    //        }
                    //        //MessageBox.Show("Update the TaxType in Vendor master");
                    //        //txtSuppCode.Clear();
                    //        //return;
                    //    }
                    //    if (Convert.ToString(TaxCode) != "")
                    //    {
                    //        txtTCSPer.Text = SW.SWGet_Name("percentage", "Tbl_TaxMaster", "TaxCode", TaxCode);
                    //    }
                    //}
                        //if (Convert.ToString(Limit) == "")
                        //{
                        //    MessageBox.Show("Update the TCS Limit in Customer master");
                        //    return;
                        //}

                    if (TxtLocationCode.Text != "")
                    {
                        LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    }
                    if (txtSuppCode.Text != "")
                    {
                        VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                    }
                    break;

                case "PurInd":

                    int RowCount = GrdPOSupplier.Rows.Count;
                    ChkOpenPo.Checked = false ;
                    if ((GrdPOSupplier.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(GrdPOSupplier, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 1, 3))
                        {
                            RowCount = GrdPOSupplier.Rows.Count;
                            GrdPOSupplier[RowCount - 1, 1] = FrmViewNew.listvar;
                            GrdPOSupplier[RowCount - 1, 2] = (Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy"));
                            GrdPOSupplier[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[RowCount - 1, 4] = FrmViewNew.ListSubVar2;
                            GrdPOSupplier[RowCount - 1, 5] = FrmViewNew.ListSubVar3;
                            GrdPOSupplier[RowCount - 1, 6] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[RowCount - 1, 7] = FrmViewNew.ListSubVar2;
                            GrdPOSupplier[RowCount - 1, 9] = FrmViewNew.ListSubVar4;
                            GrdPOSupplier[RowCount - 1, 10] = FrmViewNew.ListSubVar4;
                            GrdPOSupplier[RowCount - 1, 11] = FrmViewNew.ListSubVar5;                          
                            GrdPOSupplier[RowCount - 1, 12] = FrmViewNew.ListSubVar6;
                            GrdPOSupplier[RowCount - 1, 26] = FrmViewNew.ListSubVar7;
                       
                            GrdPOSupplier[RowCount - 1, 38] = SW.SWDateNow().ToString("dd/MM/yyyy");
                            GrdPOSupplier[RowCount - 1, 39] = SW.SWDateNow().ToString("dd/MM/yyyy");
                            //TxtPaymentTerms.Text = FrmViewNew.ListSubVar3;

                            //GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[8];
                        }

                        else
                        {
                            MessageBox.Show("This Purchase Indent No Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GrdPOSupplier);
                    }
                    else
                    {
                        int selectedRow = GrdPOSupplier.Row;
                        if (SW.SWFlexGridCheckReaptedTwo(GrdPOSupplier, FrmViewNew.listvar, FrmViewNew.ListSubVar1, 1, 3))
                        {

                            GrdPOSupplier[selectedRow, 1] = FrmViewNew.listvar;
                            GrdPOSupplier[selectedRow, 2] = (Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy"));
                            GrdPOSupplier[selectedRow, 3] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[selectedRow, 4] = FrmViewNew.ListSubVar2;
                            GrdPOSupplier[RowCount - 1, 5] = FrmViewNew.ListSubVar3;
                            GrdPOSupplier[selectedRow, 6] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[selectedRow, 7] = FrmViewNew.ListSubVar2;
                            GrdPOSupplier[selectedRow, 9] = FrmViewNew.ListSubVar4;
                            GrdPOSupplier[selectedRow, 10] = FrmViewNew.ListSubVar4;
                            GrdPOSupplier[selectedRow, 11] = FrmViewNew.ListSubVar5;
                            GrdPOSupplier[selectedRow, 12] = FrmViewNew.ListSubVar6;
                            GrdPOSupplier[selectedRow, 26] = FrmViewNew.ListSubVar7;
                            GrdPOSupplier[selectedRow, 38] = SW.SWDateNow().ToString("dd/MM/yyyy");
                            GrdPOSupplier[selectedRow, 39] = SW.SWDateNow().ToString("dd/MM/yyyy");
                            //  GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[8];
                        }
                        else
                        {
                            MessageBox.Show("This Purchase Indent No Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GrdPOSupplier);
                        SubTotal();
                    }
                    break;
                case "Terms":
                    RowCount = FlxGrdCustItemMap.Rows.Count;
                    if ((FlxGrdCustItemMap.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar,1))
                        {
                            RowCount = FlxGrdCustItemMap.Rows.Count;
                            FlxGrdCustItemMap[RowCount - 1, 1] = FrmViewNew.listvar;
                            FlxGrdCustItemMap[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                        }

                        else
                        {
                            MessageBox.Show("This Terms & Condition Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }
                    else
                    {
                            int selectRow1 = FlxGrdCustItemMap.Row;
                            if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                            {

                                FlxGrdCustItemMap[selectRow1, 1] = FrmViewNew.listvar;
                                FlxGrdCustItemMap[selectRow1, 2] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Terms & Condition Already Exist", SW.strCompanyName);
                            }
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }
                    break;
                case "TermsNew":

                    TxtTermstype.Text = FrmViewNew.listvar;
                    DataTable dtnew = new DataTable();

                    dtnew = BL.POSupplierSelect("SeleteTermsType", TxtTermstype.Text, "", "", "", "", MdlAuto.StrAccYear, "", "", "", "", "");
                    int row = dtnew.Rows.Count;
                    FlxGrdCustItemMap.Rows.Count = 1;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            FlxGrdCustItemMap.Rows.Add();
                            FlxGrdCustItemMap[FlxGrdCustItemMap.Rows.Count - 1, 1] = dtnew.Rows[i]["TermsCondition"].ToString();
                            FlxGrdCustItemMap[FlxGrdCustItemMap.Rows.Count - 1, 2] = dtnew.Rows[i]["ID"].ToString();
                        }
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }
                    else
                    {
                        FlxGrdCustItemMap.Rows.Count = 1;
                        FlxGrdCustItemMap.Rows.Count = 2;
                    }
                    break;

                case "VendorItemMap":
                    int MaxRevNO = SW.SWGetMaxCode("Tbl_SupMat", "RevNo", "", "SupplierCode", txtSuppCode.Text, "");
                    string ValidTill = "";
                    ValidTill = SW.SWGet_NameThree("ValidTill", "Tbl_SupMat", "ItemCode", FrmViewNew.listvar, "SupplierCode", txtSuppCode.Text, "RevNo", Convert.ToString(MaxRevNO - 1));
                    if (Convert.ToString(ValidTill) == "")
                    {
                        MessageBox.Show("Please Update Your Price Panel", SW.strCompanyName);
                        return;
                    }
                    else
                    {
                        if (Convert.ToDateTime(ValidTill) < Convert.ToDateTime(TxtPoDate.Text))
                        {
                            MessageBox.Show("Please Update Your Price Panel", SW.strCompanyName);
                            return;
                        }

                    }
                    RowCount = GrdPOSupplier.Rows.Count;
                    if ((GrdPOSupplier.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(GrdPOSupplier, FrmViewNew.listvar, FrmViewNew.ListSubVar, 3, 4))
                        {
                            RowCount = GrdPOSupplier.Rows.Count;
                            GrdPOSupplier[RowCount - 1, 3] = FrmViewNew.listvar;
                            GrdPOSupplier[RowCount - 1, 4] = FrmViewNew.ListSubVar;
                            GrdPOSupplier[RowCount - 1, 5] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[RowCount - 1, 6] = FrmViewNew.listvar;
                            GrdPOSupplier[RowCount - 1, 7] = FrmViewNew.ListSubVar;
                            //string UOM = SW.SWGet_Name("PurchaseUom", "tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            //if (UOM != "")
                            //{
                            //    GrdPOSupplier[RowCount - 1, 10] = UOM;
                            //}
                            //else
                            //{
                            if (CmbType.Text == "Against Internal Order")
                            {
                                GrdPOSupplier[RowCount - 1, 9] = FrmViewNew.ListSubVar5;
                                GrdPOSupplier[RowCount - 1, 10] = FrmViewNew.ListSubVar5;
                            }


                            GrdPOSupplier[RowCount - 1, 11] = FrmViewNew.ListSubVar2;
                            //    }

                            GrdPOSupplier[RowCount - 1, 12] = FrmViewNew.ListSubVar3;
                            GrdPOSupplier[RowCount - 1, 37] = FrmViewNew.ListSubVar4;
                            //String ab = SW.SWGet_Name("LocationCode", "Tbl_POSupplierHd", "PoNo", PoNo);
                            //new
                            GrdPOSupplier[RowCount - 1, 26] = FrmViewNew.ListSubVar6;
                            GrdPOSupplier[RowCount - 1, 38] = SW.SWDateNow().ToString("dd/MM/yyyy");
                            GrdPOSupplier[RowCount - 1, 39] = SW.SWDateNow().ToString("dd/MM/yyyy");
                            //if(
                            //GrdPOSupplier[RowCount - 1, 37] = FrmViewNew.ListSubVar4;


                            GrdPOSupplier.Cols[12].AllowEditing = false;
                        }
                        else
                        {
                            MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        int selectedRow = GrdPOSupplier.Row;
                        if (SW.SWFlexGridCheckReaptedTwo(GrdPOSupplier, FrmViewNew.listvar, FrmViewNew.ListSubVar, 3, 4))
                        {

                            GrdPOSupplier[selectedRow, 3] = FrmViewNew.listvar;
                            GrdPOSupplier[selectedRow, 4] = FrmViewNew.ListSubVar;
                            GrdPOSupplier[selectedRow, 5] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[selectedRow, 6] = FrmViewNew.listvar;
                            GrdPOSupplier[selectedRow, 7] = FrmViewNew.ListSubVar;
                            //string UOM = SW.SWGet_Name("PurchaseUom", "tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            //if (UOM != "")
                            //{
                            //    GrdPOSupplier[RowCount - 1, 10] = UOM;
                            //}
                            //else
                            //{
                            if (CmbType.Text == "Against Internal Order")
                            {
                                GrdPOSupplier[selectedRow, 9] = FrmViewNew.ListSubVar5;
                            }

                            GrdPOSupplier[selectedRow, 11] = FrmViewNew.ListSubVar2;
                            //}
                            //  GrdPOSupplier[selectedRow,10] = FrmViewNew.ListSubVar1;
                            GrdPOSupplier[selectedRow, 12] = FrmViewNew.ListSubVar3;
                            GrdPOSupplier[selectedRow, 37] = FrmViewNew.ListSubVar4;
                            GrdPOSupplier[selectedRow, 26] = FrmViewNew.ListSubVar6;
                            GrdPOSupplier[selectedRow, 38] = SW.SWDateNow().ToString("dd/MM/yyyy");
                            GrdPOSupplier[selectedRow, 39] = SW.SWDateNow().ToString("dd/MM/yyyy");
                            GrdPOSupplier.Cols[12].AllowEditing = false;
                            //SW.SWGet_NameTwo("Rate", "Tbl_SupMat", "ItemCode", FrmViewNew.listvar, "SupplierCode", txtSuppCode.Text);
                            //   GrdPOSupplier[selectedRow, 9] = true;
                            // GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[8];
                        }
                        else
                        {
                            MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
                        }
                    }
                    break;

                case "CommonItem":
                    int selectRow = GrdPOSupplier.Row;
                    GrdPOSupplier[selectRow, 6] = FrmViewNew.listvar;
                    GrdPOSupplier[selectRow, 7] = FrmViewNew.ListSubVar;
                    break;

                case "InspBy":
                    TxtInspBy.Text = FrmViewNew.ListSubVar;
                    TxtPreparedByCode.Text = FrmViewNew.listvar;
                    TxtAppBy.Focus();
                    break;
                case "Item":
                    TxtSItemCode.Text = FrmViewNew.listvar;
                    TxtSItemName.Text = FrmViewNew.ListSubVar;
                    TxtSItemCode.ForeColor = Color.Black;
                    break;
                case "AppBy":
                    TxtAppBy.Text = FrmViewNew.ListSubVar;
                    break;

                case "SalesTax":
                    txtSaleTaxCode.Text = FrmViewNew.listvar;
                    txtSaleTaxName.Text = FrmViewNew.ListSubVar;

                    DataTable dt = BL.POSupplierSelect("ExciseTaxValue", txtSaleTaxCode.Text, "", "", "", "", MdlAuto.StrAccYear, "", "", "", "",TxtSItemCode.Text);
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            TxtSTPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtLedgeCodeSaleTax.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtLedgeNameSaleTax.Text = dt.Rows[0]["SDescription1"].ToString();
                        }
                        CalculateNetTotal();
                    }
                    break;

                case "ExciseTax":
                    txtExcisetaxCode.Text = FrmViewNew.listvar;
                    txtExciseTaxName.Text = FrmViewNew.ListSubVar;
                    dt = BL.POSupplierSelect("ExciseTaxValue", txtExcisetaxCode.Text, "", "", "", "", MdlAuto.StrAccYear, "", "", "", "",TxtSItemCode.Text);
                    if (dt.Rows.Count > 0)
                    {
                        if (dt.Rows[0]["SPercentage1"].ToString() != "")
                        {
                            txtEdPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage1"].ToString()).ToString();
                            txtLedgeCodeExcise.Text = dt.Rows[0]["AccCode1"].ToString();
                            txtLedgeNameExcise.Text = dt.Rows[0]["SDescription1"].ToString();

                        }
                        if (dt.Rows[0]["SPercentage2"].ToString() != "")
                        {
                            TxtCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage2"].ToString()).ToString();
                            txtLedgeCodeCess.Text = dt.Rows[0]["AccCode2"].ToString();
                            txtLedgeNameCess.Text = dt.Rows[0]["SDescription2"].ToString();
                        }
                        if (dt.Rows[0]["SPercentage3"].ToString() != "")
                        {
                            TxtShCessPer.Text = Convert.ToDouble(dt.Rows[0]["SPercentage3"].ToString()).ToString();
                            txtLedgeCodeShCess.Text = dt.Rows[0]["AccCode3"].ToString();
                            txtLedgeNameShCess.Text = dt.Rows[0]["SDescription3"].ToString();
                        }
                        CalculateNetTotal();
                    }
                    break;

                case "PaymentTerms":
                    TxtPaymentTerms.Text = FrmViewNew.listvar;
                    break;
            }

        }

        public void DisplayHeaderTable(string PoNo)
        {
            int CurrentRow = GrdSupplierPO.Row;
            DataTable dt = new DataTable();
            if (Approve != "1")
            {
                po = Convert.ToString(GrdSupplierPO[CurrentRow, 1]);
            }
            else
            {
                po = PoNo;
            }
            dt = BL.POSupplierSelect("SelectHd", po, "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);
            if (dt.Rows.Count > 0)
            {
                TxtIncPO.Text = dt.Rows[0]["Inc_No"].ToString();
                TxtPoDate.Clear();
                if (Convert.ToString(dt.Rows[0]["PoDate"]) == "")
                {
                    TxtPoDate.Text = "";
                }
                else
                {
                    TxtPoDate.Text = (Convert.ToDateTime(dt.Rows[0]["PoDate"]).ToString("dd/MM/yyyy"));
                }
                txtSuppCode.Text = dt.Rows[0]["SupCode"].ToString();
                TxtSuppName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[0]["SupCode"].ToString());
                TxtSupRefNo.Text = dt.Rows[0]["SupRefCode"].ToString();
                if (Convert.ToString(dt.Rows[0]["SupRefDate"]) == "")
                {
                    TxtSupRefDt.Text = "";
                }
                else
                {
                    TxtSupRefDt.Text = (Convert.ToDateTime(dt.Rows[0]["SupRefDate"]).ToString("dd/MM/yyyy"));
                }
                TxtOurRefNo.Text = dt.Rows[0]["OurRefCode"].ToString();
                if (Convert.ToString(dt.Rows[0]["OurRefDate"]) == "")
                {
                    TxtOurRefDt.Text = "";
                }
                else
                {
                    TxtOurRefDt.Text = (Convert.ToDateTime(dt.Rows[0]["OurRefDate"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["DueDate"]) == "")
                {
                    TxtDueDate.Text = "";
                }
                else
                {
                    TxtDueDate.Text = (Convert.ToDateTime(dt.Rows[0]["DueDate"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["ChkOpen"].ToString()) == "1")
                {
                    ChkOpenPo.Checked = true;
                }
                else
                {
                    ChkOpenPo.Checked = false;
                }
                if (Convert.ToString(dt.Rows[0]["ChkClose"].ToString()) == "1")
                {
                    ChkPOClose.Checked = true;
                }
                else
                {
                    ChkPOClose.Checked = false;
                }
                if (Convert.ToString(dt.Rows[0]["Valid"]) == "")
                {
                    TxtValidupto.Text = "";
                }
                else
                {
                    TxtValidupto.Text = (Convert.ToDateTime(dt.Rows[0]["Valid"]).ToString("dd/MM/yyyy"));
                }
                TxtPackFwdPer.Text = dt.Rows[0]["PackFwdPer"].ToString();
                TxtPackFwdAmt.Text = dt.Rows[0]["PackFwdAmt"].ToString();
                txtEdPer.Text = dt.Rows[0]["EDPer"].ToString();
                txtEdAmount.Text = dt.Rows[0]["EDAmt"].ToString();
                TxtCessPer.Text = dt.Rows[0]["CessPer"].ToString();
                TxtCessAmt.Text = dt.Rows[0]["CessAmt"].ToString();
                TxtShCessPer.Text = dt.Rows[0]["SHCessPer"].ToString();
                TxtShCessAmt.Text = dt.Rows[0]["SHCessAmt"].ToString();
                TxtSTPer.Text = dt.Rows[0]["TaxPer"].ToString();
                TxtSTAmt.Text = dt.Rows[0]["TaxAmt"].ToString();
                CmbSTType.Text = SW.ComboboxEdit(dt.Rows[0]["TaxType"].ToString());
                TxtOtherCharges.Text = dt.Rows[0]["Charges"].ToString();
                TxtPaymentTerms.Text = dt.Rows[0]["PayTerm"].ToString();
                CmbModeOfDis.Text = SW.ComboboxEdit(dt.Rows[0]["Despatch"].ToString());
                txtDeliveryCode.Text = dt.Rows[0]["DeliveryCode"].ToString();
                TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                TxtFreight.Text = dt.Rows[0]["Freight"].ToString();
                TxtInsurance.Text = dt.Rows[0]["Insurance"].ToString();
                TxtGrandTotal.Text = dt.Rows[0]["GrandTotal"].ToString();
                TxtNetTotal.Text = dt.Rows[0]["NetAmt"].ToString();
                TxtRoundAmt.Text = dt.Rows[0]["RoundAmt"].ToString();
                TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                TxtPreparedByCode.Text = dt.Rows[0]["InspBy"].ToString();
                TxtInspBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtPreparedByCode.Text);
                TxtAppBy.Text = dt.Rows[0]["AppBy"].ToString();
                if (TxtInspBy.Text.Trim() == "")
                {
                    TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
                    TxtPreparedByCode.Text = MdlAuto.StrLoginEmployeeCode;
                }
                txtExcisetaxCode.Text = dt.Rows[0]["EdTaxCode"].ToString();
                txtExciseTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtExcisetaxCode.Text);
                txtSaleTaxCode.Text = dt.Rows[0]["SaleTaxCode"].ToString();
                txtSaleTaxName.Text = SW.SWGet_Name("Description", "Tbl_TaxMaster", "TaxCode", txtSaleTaxCode.Text);
                CmbFreight.Text = SW.ComboboxEdit(dt.Rows[0]["FrieghtType"].ToString());
                ChkWithSchedule.Enabled = false;

                CmbPOType.Text = dt.Rows[0]["POType"].ToString();
                CmbPOType.Enabled = false;
                txtCurrencyCode.Text = dt.Rows[0]["CurrencyCode"].ToString();
                txtCurrencyName.Text = SW.SWGet_Name("CurrencyName", "Tbl_CurrencyMaster", "CurrencyCode", txtCurrencyCode.Text);
                CmbMatType.Text = dt.Rows[0]["MaterialType"].ToString();
                CmbMatType.Enabled = false;
                txtCurrencyValue.Text = dt.Rows[0]["CurrencyValue"].ToString();
                if (Convert.ToString(dt.Rows[0]["ChkSch"].ToString()) == "1")
                {
                    ChkWithSchedule.Checked = true;
                }
                else
                {
                    ChkWithSchedule.Checked = false;
                }
                TxtRem.Text = dt.Rows[0]["CloseRemarks"].ToString();
                TxtReqByCode.Text = dt.Rows[0]["RequestBy"].ToString();
                TxtRequestBy.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtReqByCode.Text);
                TxtDepartCode.Text = dt.Rows[0]["Department"].ToString();
                TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartCode.Text);
                TxtApprovedBy.Text = dt.Rows[0]["ApprovedBy"].ToString();
                if (dt.Rows[0]["Status"].ToString() == "")
                    CmbStatus.Text = "Pending";
                else
                    CmbStatus.Text = dt.Rows[0]["Status"].ToString();
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtDeliveryTerms.Text = dt.Rows[0]["DeliveryTerms"].ToString();
                TxtplaceofdespatchCode.Text = dt.Rows[0]["PlaceofDispatch"].ToString();
                TxtplaceofdespatchName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtplaceofdespatchCode.Text);
                txtTCSPer.Text = dt.Rows[0]["TCSPer"].ToString();
                //txtTcsAmount.Text = dt.Rows[0]["TcsAmount"].ToString();

                if (Convert.ToString(dt.Rows[0]["TcsAmount"].ToString()) == "")
                {
                    txtTcsAmount.Text = "0.00";
                }
                else
                {
                    txtTcsAmount.Text = dt.Rows[0]["TcsAmount"].ToString();
                }

                TxtApprovalRemarks.Text = dt.Rows[0]["ApprovalRemarks"].ToString();
                CmbType.Text = dt.Rows[0]["PType"].ToString();
                CmbType.Enabled = false;
                TxtInternalWoNo.Text = dt.Rows[0]["InternalWono"].ToString();
                if (Convert.ToString(dt.Rows[0]["EffectiveDate"]) == "")
                {
                    TxtEffectiveDt.Text = "";
                }
                else
                {
                    TxtEffectiveDt.Text = (Convert.ToDateTime(dt.Rows[0]["EffectiveDate"]).ToString("dd/MM/yyyy"));
                }

                
                LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                if (txtSuppCode.Text != "")
                {
                   VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                }
                if (Convert.ToString(dt.Rows[0]["SupWOMAP"].ToString()) == "1")
                {
                    ChkSupWMap.Checked = true;
                }
                else
                {
                    ChkSupWMap.Checked = false;
                }

            }
        }

        public void DisplayDtTable(string PoNo)
        {
            int CurrentRow = GrdSupplierPO.Row;
            GrdPOSupplier.Rows.Count = 1;
            if (Approve != "1")
            {
                po = Convert.ToString(GrdSupplierPO[CurrentRow, 1]);
            }
            else
            {
                po = PoNo;
            }
            DataTable dt = BL.POSupplierSelect("SelectDt", po, "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdPOSupplier.Rows.Add();
                    GrdPOSupplier[i + 1, 1] = dt.Rows[i]["PurchaseIndentNo"].ToString();
                    if (Convert.ToString(dt.Rows[i]["PurchaseIndentDate"]) == "")
                    {
                        GrdPOSupplier[i + 1, 2] = "";
                    }
                    else
                    {
                        GrdPOSupplier[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPOSupplier[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 4] = dt.Rows[i]["ItemName"].ToString();
                    if (Convert.ToString(dt.Rows[i]["CustomerPartNo"]) == "" || Convert.ToString(dt.Rows[i]["CustomerPartNo"]) == null)
                    {
                        GrdPOSupplier[i + 1, 5] = SW.SWGet_Name("CustomerpartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    }
                    else
                    {
                        GrdPOSupplier[i + 1, 5] = dt.Rows[i]["CustomerPartNo"].ToString();
                    }
                   // GrdPOSupplier[i + 1, 5] = dt.Rows[i]["CustomerPartNo"].ToString();
                    GrdPOSupplier[i + 1, 6] = dt.Rows[i]["CommonItemCode"].ToString();
                    if (string.IsNullOrEmpty(dt.Rows[i]["CommonItemCode"].ToString()))
                    {
                        GrdPOSupplier[i + 1, 7] = "";
                    }
                    else
                    {
                        DataTable dt1 = BL.POSupplierSelect("GetItemName", dt.Rows[i]["CommonItemCode"].ToString(), "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);
                        if (dt1.Rows.Count > 0)
                        {
                            GrdPOSupplier[i + 1, 7] = dt1.Rows[0]["ItemName"].ToString();
                        }
                        else
                        {
                            GrdPOSupplier[i + 1, 7] = "";
                        }
                    }
                    GrdPOSupplier[i + 1, 8] = dt.Rows[i]["Model"].ToString();
                    GrdPOSupplier[i + 1, 9] = dt.Rows[i]["ReqQty"].ToString();
                    GrdPOSupplier[i + 1, 10] = dt.Rows[i]["OrdQty"].ToString();
                    GrdPOSupplier[i + 1, 11] = dt.Rows[i]["UOM"].ToString();
                    GrdPOSupplier[i + 1, 12] = dt.Rows[i]["Rate"].ToString();
                    GrdPOSupplier[i + 1, 13] = dt.Rows[i]["Amount"].ToString();
                    GrdPOSupplier[i + 1, 14] = dt.Rows[i]["AccessibleRate"].ToString();
                    GrdPOSupplier[i + 1, 15] = dt.Rows[i]["AccessibleAmount"].ToString();

                    if (Convert.ToString(dt.Rows[i]["POClose"]) == "1")
                    {
                        GrdPOSupplier[i + 1, 16] = true;
                    }
                    else
                    {
                        GrdPOSupplier[i + 1, 16] = false;
                    }
                    if (string.IsNullOrEmpty(dt.Rows[i]["POCloseDate"].ToString()))
                    {
                        GrdPOSupplier[i + 1, 17] = "";
                    }
                    else
                    {

                        GrdPOSupplier[i + 1, 17] = Convert.ToDateTime(dt.Rows[i]["POCloseDate"]).ToString("dd/MM/yyyy");
                    }
                    GrdPOSupplier[i + 1, 18] = dt.Rows[i]["Purpose"].ToString();
                    GrdPOSupplier[i + 1, 19] = dt.Rows[i]["DiscountPer"].ToString();
                    GrdPOSupplier[i + 1, 20] = dt.Rows[i]["DiscountAmount"].ToString();
                    GrdPOSupplier[i + 1, 21] = dt.Rows[i]["TotalAmount"].ToString();

                    GrdPOSupplier[i + 1, 22] = dt.Rows[i]["PackingPer"].ToString();
                    GrdPOSupplier[i + 1, 23] = dt.Rows[i]["PackingAmount"].ToString();
                    GrdPOSupplier[i + 1, 24] = dt.Rows[i]["FreightPer"].ToString();
                    GrdPOSupplier[i + 1, 25] = dt.Rows[i]["FreightAmount"].ToString();

                    GrdPOSupplier[i + 1, 26] = dt.Rows[i]["GstPercentage"].ToString();
                    GrdPOSupplier[i + 1, 27] = dt.Rows[i]["CGstPercentage"].ToString();
                    GrdPOSupplier[i + 1, 28] = dt.Rows[i]["CGstAmount"].ToString();
                    GrdPOSupplier[i + 1, 29] = dt.Rows[i]["SGstPercentage"].ToString();
                    GrdPOSupplier[i + 1, 30] = dt.Rows[i]["SGstAmount"].ToString();
                    GrdPOSupplier[i + 1, 31] = dt.Rows[i]["IGstPercentage"].ToString();
                    GrdPOSupplier[i + 1, 32] = dt.Rows[i]["IGstAmount"].ToString();
                    GrdPOSupplier[i + 1, 33] = dt.Rows[i]["UGstPercentage"].ToString();
                    GrdPOSupplier[i + 1, 34] = dt.Rows[i]["UGstAmount"].ToString();
                    GrdPOSupplier[i + 1, 35] = dt.Rows[i]["NetAmount"].ToString();  
                    GrdPOSupplier[i + 1, 36] = dt.Rows[i]["Remarks"].ToString();
                    GrdPOSupplier[i + 1, 37] = dt.Rows[i]["HsnCode"].ToString();
                    if (string.IsNullOrEmpty(dt.Rows[i]["EffectiveDate"].ToString()))
                    {
                       GrdPOSupplier[i + 1, 38] = "";
                    }
                    else
                    {

                        GrdPOSupplier[i + 1, 38] = Convert.ToDateTime(dt.Rows[i]["EffectiveDate"]).ToString("dd/MM/yyyy");
                    }
                    if (string.IsNullOrEmpty(dt.Rows[i]["ETA"].ToString()))
                    {
                        GrdPOSupplier[i + 1, 39] = TxtPoDate.Text;
                    }
                    else
                    {

                        GrdPOSupplier[i + 1, 39] = Convert.ToDateTime(dt.Rows[i]["ETA"]).ToString("dd/MM/yyyy");
                    }
                    
                }

                SW.SWRowHeaderNocomp(GrdPOSupplier);
                if (TxtLocationCode.Text != "")
                {
                    MdlAuto.LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (txtSuppCode.Text != "")
                {
                    MdlAuto.VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                }
               
                SubTotal();
               
            }

        }

        public void DisplayScheduleTable(string PoNo)
        {
            DtData1.Rows.Clear();
            DataTable Dt = new DataTable();

            Dt = BL.POSupplierSelect("SupSchedule", PoNo, "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);

            for (int i = 0; i < Dt.Rows.Count; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["PoNo"] = Dt.Rows[i]["PoNo"].ToString();
                DRow1["PurIndNo"] = Dt.Rows[i]["PurIndNo"].ToString();
                DRow1["ItemCode"] = Dt.Rows[i]["ItemCode"].ToString();
                DRow1["ScheduleDate"] = Dt.Rows[i]["ScheduleDate"].ToString();
                DRow1["ScheduleQty"] = Dt.Rows[i]["ScheduleQty"].ToString();
                DRow1["RowNo"] = Dt.Rows[i]["RowNo"].ToString();
                DRow1["SINO"] = Dt.Rows[i]["SINO"].ToString();
                DtData1.Rows.Add(DRow1);
            }
        }
        public void DisplaypoTermsCondition(string PoNo)
        {
            DtData7 = new DataTable();
            DataTable Dt = new DataTable();
            DtData7.Columns.Add(new DataColumn("PoNo", typeof(string)));
            DtData7.Columns.Add(new DataColumn("PoDate", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TermsCondition", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TermsId", typeof(string)));
            DtData7.Columns.Add(new DataColumn("TermsType", typeof(string)));
            DtData7.Columns.Add(new DataColumn("SINO", typeof(int)));

            DataTable dt = BL.POSupplierSelect("sELECTerms", po, "", "", "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int j = 0; j < dt.Rows.Count; j++)
                {
                    DRow8 = DtData7.NewRow();
                    DRow8["PoNo"] = dt.Rows[j]["PoNo"].ToString();
                    DRow8["PoDate"] = TxtPoDate.Text;
                    DRow8["TermsCondition"] = dt.Rows[j]["TermsCondition"].ToString();
                    DRow8["TermsId"] = dt.Rows[j]["TermsId"].ToString();
                    DRow8["TermsType"] = dt.Rows[j]["TermsType"].ToString();
                    DRow8["SINO"] = Convert.ToInt32(dt.Rows[j]["SINO"].ToString());
                    DtData7.Rows.Add(DRow8);
                }

            }
        }

        private void txtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Sup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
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

        private void txtSuppCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtplaceofdespatchCode.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Sup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                }
              
            }
            else
            {
                MessageBox.Show("Place Of Despatch Should Not Be Empty", SW.strCompanyName);
                return;
            }

        }

        private void GridPOSupplier_KeyDown(object sender, KeyEventArgs e)
        {



        }

        private void Digit()
        {
            if (txtEdPer.Text == "") txtEdPer.Text = "0.00";
            if (TxtFreight.Text == "") TxtFreight.Text = "0.00";
            if (TxtCessPer.Text == "") TxtCessPer.Text = "0.00";
            if (TxtShCessPer.Text == "") TxtShCessPer.Text = "0.00";
            if (TxtSTPer.Text == "") TxtSTPer.Text = "0.00";
            if (TxtPackFwdPer.Text == "") TxtPackFwdPer.Text = "0.00";
            if (txtEdAmount.Text == "") txtEdAmount.Text = "0.00";
            if (TxtCessAmt.Text == "") TxtCessAmt.Text = "0.00";
            if (TxtShCessAmt.Text == "") TxtShCessAmt.Text = "0.00";
            if (TxtSTAmt.Text == "") TxtSTAmt.Text = "0.00";
            if (TxtOtherCharges.Text == "") TxtOtherCharges.Text = "0.00";
            if (TxtPackFwdAmt.Text == "") TxtPackFwdAmt.Text = "0.00";
            if (TxtGrandTotal.Text == "") TxtGrandTotal.Text = "0.00";
            if (TxtNetTotal.Text == "") TxtNetTotal.Text = "0.00";
            if (TxtRoundAmt.Text == "") TxtRoundAmt.Text = "0.00";
            if (TxtAccessTot.Text == "") TxtAccessTot.Text = "0.00";
            if (TxtDiscountAmt.Text == "") TxtDiscountAmt.Text = "0.00";
        }

        private void GridPOSupplier_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            check();
            int selectedRow = GrdPOSupplier.Row;
            if (GrdPOSupplier.ColSel == 13)
            {
                if (StrAction == "Save")
                {
                    GrdPOSupplier[selectedRow, 14] = (GrdPOSupplier[selectedRow, 12].ToString());
                    SubTotal();
                    GrdPOSupplier[selectedRow, 15] = (GrdPOSupplier[selectedRow, 13]).ToString();
                }
                ChkOrdQty();
                SubTotal();
            }

            //if (GrdPOSupplier.ColSel == 9)
            //{
            //    if (StrAction == "Save")
            //    {
            //        if (!string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectedRow, 1])))
            //        {
            //            if ((Convert.ToDouble(GrdPOSupplier[selectedRow, 8])) < (Convert.ToDouble(GrdPOSupplier[selectedRow, 9])))
            //            {

            //                MessageBox.Show("Required Quantity should not be grater then Order Quantity:", SW.strCompanyName);
            //                GrdPOSupplier[selectedRow, 9] = "0.00";


            //            }
            //        }

            //    }
            //}

            if (GrdPOSupplier.ColSel == 13 || GrdPOSupplier.ColSel == 14)
            {
                ChkOrdQty();
                SubTotal();
            }
            lblhelp1.Visible = false;
            lblhelp2.Visible = false;
            lblRowIns.Visible = false;
            lblrowDelete.Visible = false;

        }

        private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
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

        private void CmbStatus_Leave(object sender, EventArgs e)
        {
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

        private void CmbStatus_BackColorChanged(object sender, EventArgs e)
        {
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

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbStatus_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void ChkOrdQty()
        {
            //Double IndQty, OrdQty;
            //for (int i = 0; i < GridPOSupplier.RowCount - 1; i++)
            //{
            //    IndQty = Convert.ToDouble(GridPOSupplier.Rows[i].Cells[9].Value);
            //    OrdQty = Convert.ToDouble(GridPOSupplier.Rows[i].Cells[10].Value);
            //    if (OrdQty > IndQty)
            //    {
            //        MessageBox.Show("Order Qty should not be greater than Required Qty");
            //        GridPOSupplier.Rows[i].Cells[10].Value = 0;
            //    }
            //}
        }
        private void ChkStockQty()
        {
               int selectedRow = GrdPOSupplier.Row;
               Double MaxStock, OrderQty,ChkStockQty,AvaibleStock = 0;
           
               for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
               {

                   String Itemcode = Convert.ToString(GrdPOSupplier[i + 1 , 3]);
                  
                   DataTable dt = new DataTable();
                   dt = BL.POSupplierSelect("ITemStock", Itemcode, "", "", "", "", "", "", "", "", "", "");

                   if (dt.Rows.Count > 0)
                   {
                       if (Convert.ToDouble(dt.Rows[0]["MaxStockQty"].ToString()) > 0)
                       {
                           String S = SW.SWGet_Name("Quantity", "Tbl_ItemStock", "ItemCode", Itemcode);
                           if (Convert.ToString(S) != "" && Convert.ToString(S) != null)
                           {
                               ChkStockQty = Convert.ToDouble(SW.SWGet_Name("Quantity", "Tbl_ItemStock", "ItemCode", Itemcode));
                           }
                           else
                           {
                               ChkStockQty = 0.00;
                           }
                           MaxStock = Convert.ToDouble(dt.Rows[0]["MaxStockQty"].ToString());
                           AvaibleStock = MaxStock - ChkStockQty;
                           OrderQty = Convert.ToDouble(GrdPOSupplier[i + 1, 10]);
                           if (AvaibleStock < OrderQty)
                           {
                               MessageBox.Show(Itemcode + "-" + " MaximumStock  is  " + MaxStock + "," + "Stock Avaiable is  " + ChkStockQty + "," + "so Maximum order qty " + AvaibleStock + "only allow", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                               GrdPOSupplier[i + 1, 10] = 0;
                           }
                       }
                   }
                   
               }
        }
        private void CalculateNetTotal()
        {
            Digit();
            check();
            if (Convert.ToDouble(TxtGrandTotal.Text) > 0)
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                //if (TxtPackFwdPer.Text != "0.00")
                //{
                //    Double PFPer = Convert.ToDouble(TxtPackFwdPer.Text);
                //    Double PFAmt = PFPer * ((Convert.ToDouble(TxtGrandTotal.Text)) / 100);
                //    TxtPackFwdAmt.Text = STCOM.STRndFormatNo(PFAmt, 2).ToString();
                //}
                

                    //if (txtTCSPer.Text != "")
                    //{
                    //    String TaxCode = "", TaxType = "", TCSLimit11 = "";
                    //    TaxType = SW.SWGet_Name("CmbTCSType", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                    //    TaxCode = SW.SWGet_Name("TCS", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                    //    TCSLimit11 = SW.SWGet_Name("TCSLimit", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                        
                    //    if (Convert.ToString(TaxType) == "Yes")
                    //    {
                    //        if (Convert.ToString(TCSLimit11) != "")
                    //        {
                    //            DataTable TCSLimit = new DataTable();
                    //            TCSLimit = BL.SelectSupplierMaster(txtSuppCode.Text, "TCSLimit", SW.AccountYear(), "", "");
                    //            Double TcsPer = Convert.ToDouble(txtTCSPer.Text);
                    //            double OverallSubTotal = Convert.ToDouble(TCSLimit.Rows[0]["TCSLimit"]);
                    //            double CurrentSubTotal = Convert.ToDouble(TxtGrandTotal.Text);
                    //            double OverallGSTTotal = Convert.ToDouble(TxtTaxtotal.Text);
                    //            double TCSLimit2 = 0.00;
                    //            Double TCS = OverallSubTotal + CurrentSubTotal + OverallGSTTotal;
                    //            if (TCS >= 5000000)
                    //            {
                    //                //MessageBox.Show("TCS Limit is Crossed " + TCSLimit.Rows[0]["TCSLimit"].ToString(), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //                TCSLimit1 = Convert.ToDouble(TxtGrandTotal.Text);
                    //                TCSLimit2 = Convert.ToDouble(TxtTaxtotal.Text);
                    //                TCSAmount = ((TCSLimit1 + TCSLimit2) * TcsPer) / 100;
                    //                txtTcsAmount.Text = STCOM.STRndFormatNo(TCSAmount, 2).ToString();
                    //            }
                    //            else
                    //            {
                    //                //PanNo = SW.SWGet_Name("PanNo", "Tbl_CustomerHt", "CustomerCode", TxtCustCode.Text);
                    //                //if (PanNo != "")
                    //                //{
                    //                //    TCSLimit1 = Convert.ToDouble(TxtSubTot.Text);
                    //                //   // TCSPer = TCSLimit1 / 100;
                    //                //    TCSAmount = TCSLimit1 / 100;
                    //                //    txtTcsAmount.Text = STCOM.STRndFormatNo(TCSAmount, 2).ToString();
                    //                //}
                    //                //else
                    //                //{
                    //                txtTcsAmount.Text = "0.00";
                    //                // }
                    //            }
                    //        }
                    //        else
                    //        {
                    //            //DataTable TCSLimit = new DataTable();
                    //            //TCSLimit = BL.SelectSupplierMaster(txtSuppCode.Text, "TCSLimit", "", "", SW.AccountYear());
                    //            //String TCSPER1 = "0.075";
                    //            //Double TcsPer = Convert.ToDouble(TCSPER1);
                    //            double TCSLimit2 = 0.00;
                    //            Double TcsPer = Convert.ToDouble(txtTCSPer.Text);
                    //            TCSLimit1 = Convert.ToDouble(TxtGrandTotal.Text);
                    //            TCSLimit2 = Convert.ToDouble(TxtTaxtotal.Text);
                    //            TCSAmount = ((TCSLimit1 + TCSLimit2) * TcsPer) / 100;
                    //            txtTcsAmount.Text = STCOM.STRndFormatNo(TCSAmount, 2).ToString();
                    //        }
                    //    }
                    //}
                
                if (txtEdPer.Text != "0.00")
                {
                    Double Edper = Convert.ToDouble(txtEdPer.Text);
                    Double Ed = Edper * ((Convert.ToDouble(TxtAccessTot.Text) + Convert.ToDouble(TxtPackFwdAmt.Text)) / 100);
                    txtEdAmount.Text = STCOM.STRndFormatNo(Ed, 2).ToString();
                }
                if (TxtCessPer.Text != "0.00")
                {
                    float Cessper = float.Parse(TxtCessPer.Text);
                    Double CessAmt = Cessper * ((Convert.ToDouble(txtEdAmount.Text)) / 100);
                    TxtCessAmt.Text = STCOM.STRndFormatNo(CessAmt, 2).ToString();
                }
                if (TxtShCessPer.Text != "0.00")
                {
                    float SHper = float.Parse(TxtShCessPer.Text);
                    Double ShAmt = SHper * ((Convert.ToDouble(txtEdAmount.Text)) / 100);
                    TxtShCessAmt.Text = STCOM.STRndFormatNo(ShAmt, 2).ToString();
                }
                if (TxtSTPer.Text != "0.00")
                {
                    float TaxPer = float.Parse(TxtSTPer.Text);
                    Double TaxAmt = TaxPer * ((Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) + Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtShCessAmt.Text) - Convert.ToDouble(TxtDiscountAmt.Text)) / 100);
                    TxtSTAmt.Text = STCOM.STRndFormatNo(TaxAmt, 2).ToString();
                }
                txtTcsAmount.Text = "0.00";
                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) +
                    Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) +
                    Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtTcsAmount.Text) + 
                    Convert.ToDouble(TxtTaxtotal.Text) + Convert.ToDouble(TxtOtherCharges.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                TxtNetTotal.Text = NetAmt.ToString("0.00");
                TxtRoundAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();

                txtTcsAmount.Text = "0.00";
                Double TCSLimit1, TCSAmount = 0.00;
                if (MdlAuto.CompanyName != "Umaa Engineers" && MdlAuto.CompanyName != "PMMC" && MdlAuto.CompanyName != "CKB")
                {
                    if (Convert.ToString(txtTCSPer.Text) != "0.00")
                    {
                        String S = SW.SWGet_Name("CmbTCSType", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                        String S1 = SW.SWGet_Name("TCSPer", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                        String S2 = SW.SWGet_Name("TCSLimit", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                        Double tcslimit1 = 0;
                        if (S2 != "")
                        {
                            tcslimit1 = Convert.ToDouble(S2);
                        }
                        else
                        {
                            tcslimit1 = 0;
                        }
                       // if (Convert.ToString(S) == "Yes" && Convert.ToString(S2) == "5000000")
                            if (Convert.ToString(S) == "Yes" && tcslimit1 > 0)
                        {
                            if (txtTCSPer.Text != "")
                            {
                                DataTable TCSLimit = new DataTable();
                                TCSLimit = BL.SelectSupplierMaster(txtSuppCode.Text, "TCSLimit", SW.AccountYear(), "", "");
                                Double TcsPer = Convert.ToDouble(txtTCSPer.Text);
                                double OverallSubTotal = Convert.ToDouble(TCSLimit.Rows[0]["TCSLimit"]);
                                double CurrentSubTotal = Convert.ToDouble(TxtNetTotal.Text);
                                Double TCS = OverallSubTotal + CurrentSubTotal;
                                if (TCS >= tcslimit1)
                                {

                                    TCSLimit1 = Convert.ToDouble(TxtNetTotal.Text);
                                    TCSAmount = ((TCSLimit1) * TcsPer) / 100;
                                    txtTcsAmount.Text = (TCSAmount).ToString();

                                    //GrdTaxDetails.Rows.Add();
                                    //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "TCS";
                                    //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = "";
                                    //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 3] = "";
                                    //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 4] = TxtTCSAmount.Text.ToString();
                                }
                                else
                                {

                                    txtTcsAmount.Text = "0.00";

                                }
                            }
                        }
                        else if (Convert.ToString(S) == "Yes")
                        {
                            txtTCSPer.Text = S1;

                            //txtTCSPer.Text = "0.075";
                            Double TcsPer = Convert.ToDouble(txtTCSPer.Text);
                            TCSLimit1 = Convert.ToDouble(TxtNetTotal.Text);
                            TCSAmount = ((TCSLimit1) * TcsPer) / 100;
                            txtTcsAmount.Text = (TCSAmount).ToString();

                            //GrdTaxDetails.Rows.Add();
                            //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "TCS";
                            //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = "";
                            //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 3] = "";
                            //GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 4] = TxtTCSAmount.Text.ToString();

                        }
                        else if (Convert.ToString(S) == "No")
                        {
                            txtTcsAmount.Text = "0.00";
                        }
                        else
                        {
                            txtTcsAmount.Text = "0.00";
                        }
                    }
                }
                else
                {
                    txtTCSPer.Text = "0.00";
                    txtTcsAmount.Text = "0.00";
                }
                NetAmt = (Convert.ToDouble(TxtGrandTotal.Text) + Convert.ToDouble(TxtPackFwdAmt.Text) +
                   Convert.ToDouble(txtEdAmount.Text) + Convert.ToDouble(TxtCessAmt.Text) +
                   Convert.ToDouble(TxtShCessAmt.Text) + Convert.ToDouble(TxtSTAmt.Text) + Convert.ToDouble(TxtFreight.Text) + Convert.ToDouble(txtTcsAmount.Text) +
                   Convert.ToDouble(TxtTaxtotal.Text) + Convert.ToDouble(TxtOtherCharges.Text) - Convert.ToDouble(TxtDiscountAmt.Text));
                TxtNetTotal.Text = NetAmt.ToString("0.00");
                TxtRoundAmt.Text = STCOM.STRndFormatNo(NetAmt, 0).ToString();
            }
            else
            {
                Digit();
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {

            TxtSupRefDt.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");

        }

        private void txtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Sup");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtPoDate_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtPackFwdPer_KeyPress(object sender, KeyPressEventArgs e)
        {

            //if (TxtPackFwdPer.Text != "")
            //{
            //    if (SW.SWPercentChk(Convert.ToDouble(TxtPackFwdPer.Text)))
            //    {
            //        TxtPackFwdPer.Text = "";
            //        TxtPackFwdPer.Focus();
            //    }
            //}
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(TxtPackFwdPer.Text), e);

        }

        private void txtEdPer_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (txtEdPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(txtEdPer.Text)))
                {
                    txtEdPer.Text = "";
                    txtEdPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(txtEdPer.Text), e);

        }

        private void TxtCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (TxtCessPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtCessPer.Text)))
                {
                    TxtCessPer.Text = "";
                    TxtCessPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(TxtCessPer.Text), e);

        }

        private void TxtShCessPer_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (TxtShCessPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtShCessPer.Text)))
                {
                    TxtShCessPer.Text = "";
                    TxtShCessPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(TxtShCessPer.Text), e);

        }

        private void TxtSTPer_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (TxtSTPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtSTPer.Text)))
                {
                    TxtSTPer.Text = "";
                    TxtSTPer.Focus();
                }
            }
            CalculateNetTotal();
            SW.SWNumeric(Convert.ToString(TxtSTPer.Text), e);

        }

        private void TxtOtherCharges_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.SWNumeric(TxtOtherCharges.Text, e);
            // CalculateNetTotal();

        }

        private void TxtPackFwdAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
           //AllowNumeric(TxtPackFwdAmt, e);
            //SW.SWNumeric(TxtPackFwdAmt.Text, e);
            //  CalculateNetTotal();
        }

        private void txtEdAmount_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtShCessAmt_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtSTAmt_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {

            TxtOurRefDt.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");

        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {

            TxtValidupto.Text = Convert.ToDateTime(DTP11.Text).ToString("dd/MM/yyyy");
        }

        private void FrmPOSupplier_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar == 14)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void TxtPackFwdPer_Validated(object sender, EventArgs e)
        {

            if (TxtPackFwdPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtPackFwdPer.Text)))
                {
                    TxtPackFwdPer.Text = "";
                    TxtPackFwdPer.Focus();
                }
            }
            CalculateNetTotal();

        }

        private void txtEdPer_Validated(object sender, EventArgs e)
        {

            if (txtEdPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(txtEdPer.Text)))
                {
                    txtEdPer.Text = "";
                    txtEdPer.Focus();
                }
            }
            CalculateNetTotal();

        }

        private void TxtCessPer_Validated(object sender, EventArgs e)
        {

            if (TxtCessPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtCessPer.Text)))
                {
                    TxtCessPer.Text = "";
                    TxtCessPer.Focus();
                }
            }
            CalculateNetTotal();

        }

        private void TxtShCessPer_Validated(object sender, EventArgs e)
        {

            if (TxtShCessPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtShCessPer.Text)))
                {
                    TxtShCessPer.Text = "";
                    TxtShCessPer.Focus();
                }
            }
            CalculateNetTotal();

        }

        private void TxtSTPer_Validated(object sender, EventArgs e)
        {

            if (TxtSTPer.Text != "")
            {
                if (SW.SWPercentChk(Convert.ToDouble(TxtSTPer.Text)))
                {
                    TxtSTPer.Text = "";
                    TxtSTPer.Text = "";
                    TxtSTPer.Focus();
                }
            }
            CalculateNetTotal();

        }

        private void TxtOtherCharges_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtOtherCharges);
            CalculateNetTotal();

        }

        private void txtSuppCode_Leave(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                LblF12.Visible = false;
            }

        }

        private void txtSuppCode_Enter(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                LblF12.Visible = true;
            }

        }


        private void TxtSupRefDt_Enter(object sender, EventArgs e)
        {

            SW.VisibleF1Hlp(DTP2, lbldate, 0);
            lbldate.Visible = true;

        }

        private void TxtSupRefDt_Leave(object sender, EventArgs e)
        {
            lbldate.Visible = false;
            if (TxtSupRefDt.Text != "")
            {
                if (TxtSupRefDt.TextLength < 10)
                {
                    SW.IsDate(TxtSupRefDt.Text);
                    TxtSupRefDt.Clear();
                }
                else
                {
                    if (SW.ValidateLeafYear(TxtSupRefDt) == false)
                    {
                        if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtSupRefDt.Text), "Purchase Order Date") == false)
                        {
                            TxtSupRefDt.Text = "";
                            TxtSupRefDt.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Invalid Date");
                    }
                }
            }

        }

        private void TxtOurRefDt_Enter(object sender, EventArgs e)
        {

            SW.VisibleF1Hlp(DTP3, lblDate1, 0);
            lblDate1.Visible = true;

        }

        private void TxtOurRefDt_Leave(object sender, EventArgs e)
        {

            lblDate1.Visible = false;
            if (TxtOurRefDt.Text != "")
            {
                if (TxtOurRefDt.TextLength < 10)
                {
                    SW.IsDate(TxtOurRefDt.Text);
                    TxtOurRefDt.Clear();
                    TxtOurRefDt.Focus();
                }
                //else
                ////{
                //    //if (SW.ValidateLeafYear(TxtSupRefDt) == false)
                //    //{
                //    //    if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
                //    //    {
                //    //        TxtOurRefDt.Text = "";
                //    //        TxtOurRefDt.Focus();
                //    //    }

                //    //}
                //    //else
                //    {
                //        MessageBox.Show("Invalid Date");
                //    }
               // }
            }

        }

        private void TxtValidupto_Enter(object sender, EventArgs e)
        {

           
        }

        private void TxtValidupto_Leave(object sender, EventArgs e)
        {

            lbldate.Visible = false;
            if (TxtValidupto.Text != "")
            {
                if (TxtValidupto.TextLength < 10)
                {
                    SW.IsDate(TxtValidupto.Text);
                    TxtValidupto.Clear();
                    TxtValidupto.Focus();
                }
                else
                {
                    if (SW.ValidateLeafYear(TxtSupRefDt) == false)
                    {
                        if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                        {
                            TxtValidupto.Text = "";
                            TxtValidupto.Focus();
                        }
                    }
                }
            }

        }

        private void TxtSupRefDt_KeyPress(object sender, KeyPressEventArgs e)
        {

            int keyascii = 0;

            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtSupRefDt);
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

        private void TxtOurRefDt_KeyPress(object sender, KeyPressEventArgs e)
        {

            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtOurRefDt);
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

        private void TxtValidupto_KeyPress(object sender, KeyPressEventArgs e)
        {

            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtValidupto);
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

        private void GSTCalculation()
        {
            //try
            //{
            //    LocationState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
            //    if (txtSuppCode.Text != "")
            //    {
            //        SupplierState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
            //    }
            //    if (TxtLocationCode.Text != "")
            //    {
            //        LocationState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
            //    }
            //    if (txtSuppCode.Text != "")
            //    {
            //        SupplierState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
            //    }
            //    double CGST = 0.00, SGST = 0.00, IGST = 0.00, UGST = 0.00;


            //    if (LocationState == SupplierState)
            //    {
            //        double _A, _Rate, _Percentage, _Amount, _Gstamount, _NetAmount, _Gstamount1;
            //        int selectedRow = GrdPOSupplier.Row;
            //        for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
            //        {
            //            _A = Convert.ToDouble(GrdPOSupplier[i + 1, 21]);
            //            _Percentage = _A / 2;
            //            _Amount = Math.Round((_Percentage / 100), 2);
            //            GrdPOSupplier[i + 1, 22] = _Percentage;
            //            GrdPOSupplier[i + 1, 24] = _Percentage;
            //            _Gstamount = _Amount * Convert.ToDouble(GrdPOSupplier[i + 1, 20]);
            //            GrdPOSupplier[i + 1, 23] = Math.Round(_Gstamount, 2);
            //            CGST = CGST + _Gstamount;
            //            _Gstamount1 = _Amount * Convert.ToDouble(GrdPOSupplier[i + 1, 20]);
            //            GrdPOSupplier[i + 1, 25] = Math.Round(_Gstamount1, 2);
            //            SGST = SGST + _Gstamount;
            //            _NetAmount = Convert.ToDouble(GrdPOSupplier[i + 1, 22]) + Convert.ToDouble(GrdPOSupplier[i + 1, 24]) + Convert.ToDouble(GrdPOSupplier[i + 1, 20]);
            //            GrdPOSupplier[i + 1, 30] = Math.Round(_NetAmount, 2);

            //        }

            //    }
            //    else if (LocationState != SupplierState)
            //    {

            //        double _A, _Rate, _Percentage, _Amount, _NetAmount, _Gstamount;
            //        int selectedRow = GrdPOSupplier.Row;
            //        for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
            //        {
            //            _A = Convert.ToDouble(GrdPOSupplier[i + 1, 21]);
            //            _Percentage = _A;
            //            _Amount = Math.Round((_Percentage / 100), 2);
            //            GrdPOSupplier[i + 1, 26] = _Percentage;
            //            _Gstamount = _Amount * Convert.ToDouble(GrdPOSupplier[i + 1, 20]);
            //            GrdPOSupplier[i + 1, 27] = Math.Round(_Gstamount, 2);
            //            IGST = IGST + _Gstamount;
            //            _NetAmount = Convert.ToDouble(GrdPOSupplier[i + 1, 27]) + Convert.ToDouble(GrdPOSupplier[i + 1, 20]);
            //            GrdPOSupplier[i + 1, 30] = Math.Round(_NetAmount, 2);
            //        }
            //    }

            //    GrdTaxDetails.Rows.Count = 1;
            //    if (CGST > 0.00)
            //    {
            //        GrdTaxDetails.Rows.Add();
            //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "CGST";
            //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = CGST.ToString("0.00");
            //    }
            //    if (SGST > 0.00)
            //    {
            //        GrdTaxDetails.Rows.Add();
            //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "SGST";
            //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = SGST.ToString("0.00");
            //    }
            //    if (IGST > 0.00)
            //    {
            //        GrdTaxDetails.Rows.Add();
            //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "IGST";
            //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString("0.00");
            //    }
            //    if (UGST > 0.00)
            //    {
            //        GrdTaxDetails.Rows.Add();
            //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "UGST";
            //        GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString("0.00");
            //    }
            //    TxtTaxtotal.Text = (CGST + SGST + IGST + UGST).ToString("0.00");
            //    SW.SWRowHeaderNocomp(GrdTaxDetails);
            //    CalculateNetTotal();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void Calculate()
        {
            TxtPackFwdPer.Text = "0";
            TxtPackFwdAmt.Text = "0";
            txtEdPer.Text = "0";
            txtEdAmount.Text = "0";
            TxtCessPer.Text = "0";
            TxtCessAmt.Text = "0";
            TxtShCessPer.Text = "0";
            TxtShCessAmt.Text = "0";
            TxtSTPer.Text = "0";
            TxtSTAmt.Text = "0";
            TxtOtherCharges.Text = "0";
            TxtGrandTotal.Text = "0";
            TxtNetTotal.Text = "0";
            TxtRoundAmt.Text = "0";
            TxtTaxtotal.Text = "0.00";
        }

        private void ChkOpenPo_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkOpenPo.Checked == true)
            {
                label41.Visible = false;
                Datetime.Visible = false;
                label42.Visible = false;
                label43.Visible = false;
                for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
                {
                    //GrdPOSupplier[i + 1, 10] = "0.00";
                    GrdPOSupplier[i + 1, 10] = "1.00";
                    textBox1.ReadOnly = true;
                }
                SubTotal();
                GrdPOSupplier.Cols[10].AllowEditing = false;
                ChkWithSchedule.Checked = true;
                //TxtNetTotal.Text="0.00";
                //TxtRoundAmt.Text = "0.00";
                TxtNetTotal.Text = "1.00";
                TxtRoundAmt.Text = "1.00";
            }
            else
            {
                label41.Visible = true;
                Datetime.Visible = true;
                label42.Visible = true;
                label43.Visible = true;
                GrdPOSupplier.Cols[10].AllowEditing = true;
                for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
                {
                    textBox1.ReadOnly = false;
                    GrdPOSupplier[i + 1, 10] = "0.00";
                }
                SubTotal();
                //ChkWithSchedule.Checked = false;
            }
        }

        private void SubTotal()
        {
            
            //GrdPOSupplier.Rows.Count = 1;
            check();
            double _Qty, _Rate, _Amount, TotalAmt, _accessibleAmt, _accessibleRate, AccessTotalAmt, _DisPer, __DisAmount, __TotDisAmount, _NetAmt;
            _Amount = 0; TotalAmt = 0; AccessTotalAmt = 0; _DisPer = 0; __TotDisAmount = 0; _NetAmt = 0;
            Double totamt = 0.00;
            double GST, GST1, _Tax, _Net, _TotTax, CGST, SGST, IGST, UTGST, _PFPer, _PFAmt, Freightper, FreightAmount, FreightAmount1,_PFAmt1;
            _Amount = 0; TotalAmt = 0; AccessTotalAmt = 0; _DisPer = 0; __TotDisAmount = 0; GST = 0.00;
            GST1 = 0.00; _Tax = 0.00; _Net = 0.00; _TotTax = 0.00; CGST = 0.00; SGST = 0.00; IGST = 0.00; UTGST = 0.00; 
            _PFPer = 0.00; _PFAmt = 0.00; _PFAmt1 = 0.00;
            Freightper = 0.00; FreightAmount = 0.00; FreightAmount1 = 0.00;
          
            int selectedRow = GrdPOSupplier.Row;
            for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
            {
                _Qty = Convert.ToDouble(GrdPOSupplier[i + 1, 10]);
                _Rate = Convert.ToDouble(GrdPOSupplier[i + 1, 12]);
                _DisPer = Convert.ToDouble(GrdPOSupplier[i + 1, 19]);
                _Amount = Convert.ToDouble(_Qty * _Rate);
                totamt = totamt + _Amount;
                if (_DisPer > 0)
                {

                    __DisAmount = _Amount * (_DisPer / 100);
                    GrdPOSupplier[i + 1, 20] = Math.Round(__DisAmount, 2);
                }
                else
                {
                    // GrdPOSupplier[i + 1, 23] = 0.00;
                    __DisAmount = Convert.ToDouble(GrdPOSupplier[i + 1, 20]);
                   // _PFAmt1 = _PFAmt1 + _PFAmt;
                }
                
                _accessibleRate = Convert.ToDouble(GrdPOSupplier[i + 1, 14]);
                _accessibleAmt = Convert.ToDouble(_Qty * _accessibleRate);
                GrdPOSupplier[i + 1, 13] = Math.Round(_Amount, 2);
              
                GrdPOSupplier[i + 1, 21] = Math.Round((_Amount - __DisAmount), 2);
                GrdPOSupplier[i + 1, 15] = Math.Round(_accessibleAmt, 2);
                _NetAmt = Convert.ToDouble(GrdPOSupplier[i + 1, 31]); 
              //  TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                TotalAmt = TotalAmt + Convert.ToDouble(_NetAmt);

                __TotDisAmount += __DisAmount;
                AccessTotalAmt = AccessTotalAmt + Convert.ToDouble(_accessibleAmt);

                _PFPer = Convert.ToDouble(GrdPOSupplier[i + 1, 22]);
                if (_PFPer > 0)
                {

                    GrdPOSupplier[i + 1, 23] = Math.Round(((_Amount - __DisAmount) * (_PFPer / 100)),2);
                    _PFAmt = Convert.ToDouble(GrdPOSupplier[i + 1, 23]);
                    _PFAmt1 = _PFAmt1 +Convert.ToDouble( _PFAmt);
                }
                else
                {
                   // GrdPOSupplier[i + 1, 23] = 0.00;
                    _PFAmt = Convert.ToDouble(GrdPOSupplier[i + 1, 23]);
                    _PFAmt1 = _PFAmt1 + _PFAmt;
                }

                TxtPackFwdAmt.Text = _PFAmt1.ToString("0.00");

                Freightper = Convert.ToDouble(GrdPOSupplier[i + 1, 24]);

                if (Freightper > 0)
                {

                    GrdPOSupplier[i + 1, 25] = Math.Round(((_Amount - __DisAmount) * (Freightper / 100)),2);
                    FreightAmount = Convert.ToDouble(GrdPOSupplier[i + 1, 25]);
                    FreightAmount1 = FreightAmount1 + Convert.ToDouble(FreightAmount);
                }
                else
                {
                   // GrdPOSupplier[i + 1, 25] = 0.00;
                    FreightAmount = Convert.ToDouble(GrdPOSupplier[i + 1, 25]);
                    FreightAmount1 = FreightAmount1 + FreightAmount;
                }

                TxtFreight.Text = FreightAmount1.ToString("0.00");



                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (txtSuppCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "Tbl_VendorHd", "PartyCode", txtSuppCode.Text);
                }
                if (Convert.ToDouble(GrdPOSupplier[i + 1, 26]) > 0.00)
                {
                    if (LState == VState)
                    {

                        GST = Convert.ToDouble(GrdPOSupplier[i + 1, 26]) / 2;
                        GST1 = 0.00;
                    }
                    else
                    {
                        GST1 = Convert.ToDouble(GrdPOSupplier[i + 1, 26]);
                        GST = 0.00;
                    }
                }
                else
                {
                    GST = 0.00;
                }
                GrdPOSupplier[i + 1, 27] = GST;
                GrdPOSupplier[i + 1, 29] = GST;
                GrdPOSupplier[i + 1, 31] = GST1;
                GrdPOSupplier[i + 1, 28] = (((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100).ToString("0.00");
                GrdPOSupplier[i + 1, 30] = (((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100).ToString("0.00");
                GrdPOSupplier[i + 1, 32] = (((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST1) / 100).ToString("0.00");
                CGST = CGST + ((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100;
                SGST = SGST + ((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST) / 100;
                IGST = IGST + ((_Amount - __DisAmount + _PFAmt + FreightAmount) * GST1) / 100;
                UTGST = 0.00;
                _Tax = Convert.ToDouble(GrdPOSupplier[i + 1, 28]) + Convert.ToDouble(GrdPOSupplier[i + 1, 30]) + Convert.ToDouble(GrdPOSupplier[i + 1, 32]) + Convert.ToDouble(GrdPOSupplier[i + 1, 34]);
                _Net = Math.Round((_Amount - __DisAmount + _PFAmt + FreightAmount), 2) + _Tax;
                GrdPOSupplier[i + 1, 35] = Math.Round(_Net, 2).ToString("0.00");
                _TotTax = _TotTax + _Tax;

            }

            GrdTaxDetails.Rows.Count = 1;
            if (CGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "CGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = CGST.ToString("0.00");
                TxtCGST.Text = GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2].ToString();
            }
            if (SGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "SGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = SGST.ToString("0.00");
                TxtSGST.Text = GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2].ToString();
            }
            if (IGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "IGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString("0.00");
                TxtIGST.Text = GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2].ToString();
            }
            if (UTGST > 0.00)
            {
                GrdTaxDetails.Rows.Add();
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 1] = "UTGST";
                GrdTaxDetails[GrdTaxDetails.Rows.Count - 1, 2] = IGST.ToString("0.00");
            }
            GrdTaxDetails[0, 0] = "Sl No";
            SW.SWRowHeaderNocomp(GrdTaxDetails);
            TxtTaxtotal.Text = _TotTax.ToString("0.00");
            TxtAccessTot.Text = AccessTotalAmt.ToString("0.00");
            TxtGrandTotal.Text = totamt.ToString("0.00");
            TxtDiscountAmt.Text = __TotDisAmount.ToString("0.00");
            //GSTCalculation();
            CalculateNetTotal();
        }

        private void CmbTaxType_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = false;

        }

        private void TxtPackFwdAmt_Validated(object sender, EventArgs e)
        {
            //SW.NumberFormat(TxtPackFwdAmt);
            //CalculateNetTotal();

        }

        private void txtEdAmount_Validated(object sender, EventArgs e)
        {

            CalculateNetTotal();


        }

        private void TxtCessAmt_Validated(object sender, EventArgs e)
        {

            CalculateNetTotal();

        }

        private void TxtShCessAmt_Validated(object sender, EventArgs e)
        {

            CalculateNetTotal();

        }

        private void TxtSTAmt_Validated(object sender, EventArgs e)
        {

            CalculateNetTotal();

        }

        private void TxtGrandTotal_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;


        }

        private void TxtNetTotal_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtRoundAmt_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtSupRefNo_Leave(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                String Tmpvar = "";
                Tmpvar = SW.SWGetTblFld("SupRefCode", "Tbl_POSupplierHd", "SupCode", txtSuppCode.Text, "Accyear", TxtAccYr.Text, "SupRefCode", TxtSupRefNo.Text);
                if (Tmpvar != "")
                {
                    if (MessageBox.Show("This Reference No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                    {
                        TxtSupRefNo.Clear();
                        TxtSupRefNo.Focus();
                    }
                }
            }

        }

        private void DTP2_Validated(object sender, EventArgs e)
        {

            if (TxtSupRefDt.Text != "")
            {
                if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtSupRefDt.Text), "Purchase Order Date") == false)
                {
                    TxtSupRefDt.Text = "";
                    TxtSupRefDt.Focus();
                }
            }
        }


        private void DTP3_Validated(object sender, EventArgs e)
        {
            //if (TxtOurRefDt.Text != "")
            //{
            //    if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
            //    {
            //        TxtOurRefDt.Text = "";
            //        TxtOurRefDt.Focus();
            //    }
            //}

        }

        private void DTP4_Validated(object sender, EventArgs e)
        {

            if (TxtValidupto.Text != "")
            {
                if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                {
                    TxtValidupto.Text = "";
                    TxtValidupto.Focus();
                }
            }

        }

        private void TxtPackFwdAmt_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtEdAmount_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtCessAmt_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtShCessAmt_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;

        }

        private void TxtSTAmt_KeyDown(object sender, KeyEventArgs e)
        {

            e.Handled = true;
        }

        private void CmbTaxType_KeyDown(object sender, KeyEventArgs e)
        {

            int ascii = Convert.ToInt16(e.KeyCode);
            if (ascii != 38 && ascii != 40)
            {
                e.Handled = true;
            }

        }

        private void TxtGrandTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtNetTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtRoundAmt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtFreight_KeyPress(object sender, KeyPressEventArgs e)
        {

            //SW.SWNumeric(TxtFreight.Text, e);
            //CalculateNetTotal();

        }

        private void TxtFreight_Validating(object sender, CancelEventArgs e)
        {

            //CalculateNetTotal();

        }

        private void GridPOSupplier_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

        }

        private void AutoValue()
        {
            txtEdPer.Text = "12";
            TxtCessPer.Text = "2";
            TxtShCessPer.Text = "1";
        }

        private void FrmPOSupplier_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Purchase Order GST");
            // SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");

        }

        private void TxtInspBy_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("InspBy");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);

        }

        private void TxtInspBy_Enter(object sender, EventArgs e)
        {
            LblHelpName.Visible = true;
        }

        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("InspBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtInspBy_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("InspBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }


        private void TxtInspBy_Leave(object sender, EventArgs e)
        {

            LblHelpName.Visible = false;

        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("AppBy");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);

        }

        private void TxtAppBy_Enter(object sender, EventArgs e)
        {

            LblHelpName.Visible = true;

        }

        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }


        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtAppBy_Leave(object sender, EventArgs e)
        {
            LblHelpName.Visible = false;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
         {
            int SelectedRow = GrdSupplierPO.Row;
            String TermsMan = SW.SWGet_Name("TermsCondMand", "Tbl_PurchaseSettingScreen", "TermsCondMand", "1");
            if (TermsMan == "1")
            {
                if (DtData7.Rows.Count == 0)
                {
                    MessageBox.Show("Please give Terms and Condition...");
                    return;
                }
            }

            if (BtnSubmit.Text == "&Submit")
            {
                CmbStatus.Text = "Pending";
                StrAction = "Save";
            }
            else if (BtnSubmit.Text == "&Update")
            {
                StrAction = "Update";
                if (ChkPreClose.Checked == true)
                {
                    TxtRem.Tag = "S Remarks";
                }
                else
                {
                    TxtRem.Tag = "";
             }   }
            
            else if (BtnSubmit.Text == "&Approve")
            {
                StrAction = "Approve";
            }


            if (CmbPOType.Text == "IMPORT")
            {
                if (txtCurrencyCode.Text == "")
                {
                    MessageBox.Show("Currency Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtCurrencyCode.Focus();
                    return;
                }
                if (txtCurrencyValue.Text == "")
                {
                    MessageBox.Show("Currency Value should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtCurrencyCode.Focus();
                    return;
                }
            }

            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtLocationCode.Focus();
                return;
            }
            if (CmbMatType.Text == "Select")
            {
                MessageBox.Show("Material Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                CmbMatType.Focus();
                return;
            }
            if (CmbPOType.Text == "Select")
            {
                MessageBox.Show("Purchase Order Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                CmbPOType.Focus();
                return;
            }
            if (txtSuppCode.Text == "")
            {
                MessageBox.Show("Supplier Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                txtSuppCode.Focus();
                return;
            }

            if (CmbFreight.Text == "Select")
            {
                MessageBox.Show("Freight should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                CmbFreight.Focus();
                return;
            }

            if (ChkOpenPo.Checked == true && TxtValidupto.Text == "")
            {
                MessageBox.Show("Valid Till Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            if (TxtValidupto.Text == "")
            {
                MessageBox.Show("Valid Till Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtValidupto.Focus();
                return;
            }
            if (ChkOpenPo.Checked == false)
            {
                if (TxtDueDate.Text == "")
                {
                    MessageBox.Show("Due Date Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtDueDate.Focus();
                    return;
                }
            }
            //if (TxtSuppName.Text == "")
            //{

            //    if (MessageBox.Show("Tax Description Not Specified Do You Want to Continue ? ", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //    {
            //        ChangeRecord(StrAction);

            //    }
            //    else
            //    {
            //        return;
            //    }

            //}
            if (ChkPreClose.Checked == false)
            {

                string Status = SW.SWGet_Name("Status", "Tbl_PoSupplierHd", "PoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text);
                if (Status == "Approved")
                {
                    if (SW.ChkReverseData("This Supplier  Purchase Order", "Tbl_PoSupplierHd", "PoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, "", "", "Supplier Purchase Order  Approval"))
                    {
                        StrAction = "Update";
                    }
                    else
                    {
                        return;
                    }
                }
                if (StrAction == "Approve")
                {

                    if (SW.ChkReverseData("This Purchase Order No", "Tbl_GrnSchedule", "PoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, "", "", "Supplier GRN"))
                    {
                        if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierAmdHd", "PoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, "", "", "Purchase Order Amendment"))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                }
                else
                {
                    if (StrAction == "Save")
                    {

                        if (ChkOpenPo.Checked == true)
                        {
                            GrdPOSupplier.Tag = "OOSSOOOOOOSNOOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                        }
                        else
                        {
                            GrdPOSupplier.Tag = "OOSSOOOOONSNNOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                        }
                    }
                    else if (StrAction == "Update")
                    {
                        if (ChkOpenPo.Checked == true)
                        {
                            GrdPOSupplier.Tag = "OOSSOOOOOOSNOOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                        }
                        else
                        {
                            GrdPOSupplier.Tag = "OOSSOOOOONSNNOOOOOOOOOOOOOOOOOOOOOOOOOOO";
                        }
                    }

                    if (SW.SWFlxGridValidate(GrdPOSupplier))
                    {
                        //if (ChkInnerQty() == false)
                        //{
                        //    return;
                        //}    

                        if (SW.ValidateForm(this))
                        {
                            //if (txtSaleTaxName.Text == "")
                            //{

                            //    if (MessageBox.Show("Tax Description Not Specified Do You Want to Continue ? ", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            //    {
                            //        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            //        {
                            //        ChangeRecord(StrAction);
                            //        }

                            //    }
                            //    else
                            //    {
                            //        return;
                            //    }

                            //}
                            //if (txtSaleTaxName.Text != "")
                            //{


                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }

                        //}
                            //if (StrAction == "Save")
                            //{
                            //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            //    {
                            //        ChangeRecord(StrAction);
                            //    }
                            //}
                            else if (StrAction == "Update")
                            {

                                if (SW.ChkReverseData("This Purchase Order No", "Tbl_GrnSchedule", "PoNo", Convert.ToString(GrdSupplierPO[SelectedRow, 1]), "", "", "Supplier GRN"))
                                {
                                    if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierAmdHd", "PoNo", Convert.ToString(GrdSupplierPO[SelectedRow, 1]), "", "", "Purchase Order Amendment"))
                                    {
                                        string apprlevel = SW.SWGet_Name("apprlevel", "Tbl_PoSupplierHd", "PoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text);
                                        if (apprlevel != "1")
                                        {
                                            MessageBox.Show("This Supplier  Purchase Order No '" + TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text + "' Moved to Approval", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            return;
                                        }
                                        else
                                        {
                                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                            {
                                                ChangeRecord(StrAction);
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            /////
            else
            {
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                }
            }
        }
        private void BtnCancel_Click(object sender, EventArgs e)
        {

            StrAction = "Cancel";

            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Purchase Order GST");
                StrAction = "Cancel";
                ShowRecord = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GrdPOSupplier.Rows.Count = 1;
                GrdPOSupplier.Rows.Count = 2;
                GrdSchedule.Rows.Clear();
                DtData1.Rows.Clear();
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                TxtLocationCode.Focus();
                CmbMatType.Items.Clear();
                CmbFreight.SelectedIndex = 0;
                CmbModeOfDis.SelectedIndex = 0;
                CmbPOType.SelectedIndex = 0;
                CmbMatType.SelectedIndex = -1;
                GrdTaxDetails.Rows.Count = 1;
                CmbSTType.SelectedIndex = 0;
                TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //ChkWithSchedule.Enabled = true;
                PnlSchedule.Visible = false;
                CmbPOType.Enabled = true;
                ChkPOClose.Visible = false;
                GrpItemSelect.Visible = false;
                DefaultValue();
                ShowRecord = "";
                ChkPreClose.Checked = false;
                ChkPreClose.Visible = false;
                lblRem.Visible = false;
                TxtRem.Visible = false;
                CmbMatType.Enabled = true;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                AutoComplete();
                String MRP = SW.SWGet_Name("MRPDetails", "Tbl_PurchaseSettingScreen", "1", "1");
                if (MRP == "Yes")
                {
                    Btn_MRP.Visible = true;
                    TxtEffectiveDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtValidupto.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    TxtDueDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    label21.Visible = false;
                    label20.Visible = false;
                    label23.Visible = false;
                    label22.Visible = false;
                    TxtDepartName.Visible = false;
                    TxtDepartCode.Visible = false;
                    TxtReqByCode.Visible = false;
                    TxtRequestBy.Visible = false;
                    TxtDepartName.Text = MdlAuto.StrUserName;
                    TxtRequestBy.Text = MdlAuto.StrUserName;
                }
                else
                {
                    Btn_MRP.Visible = false;
                    label21.Visible = true;
                    label20.Visible = true;
                    label23.Visible = true;
                    label22.Visible = true;
                    TxtDepartName.Visible = true;
                    TxtDepartCode.Visible = true;
                    TxtReqByCode.Visible = true;
                    TxtRequestBy.Visible = true;
                }
            }

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

            TxtSPoNo.Clear();
            txtSLocationCode.Clear();
            txtSLocationName.Clear();
            txtSSupplierName.Clear();
            TxtSSuppCode.Clear();
            TxtSItemCode.Clear();
            TxtSItemName.Clear();
            comboBox1.SelectedIndex = -1;
            txtSLocationCode.ForeColor = Color.Gray;
            txtSLocationCode.Text = "Press F1 For Choose";
            this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
            this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

            txtSSupplierName.ForeColor = Color.Gray;
            txtSSupplierName.Text = "Press F1 For Choose";
            this.txtSSupplierName.Leave += new System.EventHandler(this.txtSSupplierName_Leave);
            this.txtSSupplierName.Enter += new System.EventHandler(this.txtSSupplierName_Enter);
            TxtSPoNo.ForeColor = Color.Gray;
            TxtSPoNo.Text = "Press F1 For Choose";
            this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
            this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);

            TxtSItemCode.ForeColor = Color.Gray;
            TxtSItemCode.Text = "Press F1 For Choose";
            this.TxtSItemCode.Leave += new System.EventHandler(this.TxtSItemCode_Leave);
            this.TxtSItemCode.Enter += new System.EventHandler(this.TxtSItemCode_Enter);
            //TxtFrom.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            txtSLocationCode.Focus();
            SFill("ShowAll");
        }

        private void FillGrid(string Type)
        {
            //SW.SWGetUserLocation(MdlAuto.StrUserName, txtSLocationCode, txtSLocationName);
           // GrdSupplierPO.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Type != "ShowAll")
            {
                dt = BL.POSupplierSelect("FillGrid", "", "", MdlAuto.StrUserName, "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text, "",TxtSItemCode.Text);
            }
            else
            {
                dt = BL.POSupplierSelect("FillGrid1", "", "", MdlAuto.StrUserName, "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text, "",TxtSItemCode.Text);
            }
            if (dt.Rows.Count > 0)
            {
                GrdSupplierPO.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSupplierPO);
            }
            if (dt.Rows.Count == 0)
            {
                GrdSupplierPO.DataSource = dt;
                GrdSupplierPO.Refresh();
            }
                /*for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSupplierPO.Rows.Add();
                    GrdSupplierPO[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdSupplierPO[i + 1, 1] = dt.Rows[i]["PoNo"].ToString();
                    GrdSupplierPO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                    GrdSupplierPO[i + 1, 3] = dt.Rows[i]["SupplierCode"].ToString();
                    GrdSupplierPO[i + 1, 4] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SupplierCode"].ToString());
                    GrdSupplierPO[i + 1, 5] = dt.Rows[i]["ItemCode"].ToString();
                    GrdSupplierPO[i + 1, 6] = dt.Rows[i]["LocationCode"].ToString();
                    GrdSupplierPO[i + 1, 7] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                    GrdSupplierPO[i + 1, 8] = SW.SWGet_Name("Status", "Tbl_POSupplierHd", "PoNo", dt.Rows[i]["PoNo"].ToString());
                }*/
            
            /*if (Type == "ShowAll")
            {
                SW.SWRowHeaderNocomp(GrdSupplierPO);
            }*/
        }


        private void TxtSPoNo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("POSupp");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);

        }

        private void TxtSPoNo_Enter(object sender, EventArgs e)
        {

            if (TxtSPoNo.Text == "Press F1 For Choose")
            {
                TxtSPoNo.Text = "";
                TxtSPoNo.ForeColor = Color.Gray;
            }

        }

        private void TxtSPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("POSupp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("POSupp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPoNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtSPoNo.Text.Length == 0)
                {
                    TxtSPoNo.Text = "Press F1 For Choose";
                    TxtSPoNo.ForeColor = Color.Gray;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TbCtrlSuppPo_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (TbCtrlSuppPo.SelectedTab.Text == "Edit")
            {

                //StrAction = "Cancel";
                //SW.SWFormButtonStatus(this, "Cancel");
                //CodeGen();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                //StrAction = "Save";

               /* if (GrdSupplierPO.Rows.Count > 1)
                {
                    TxtPageNo.Text = "0";
                    TxtPageNo.ReadOnly = false;
                }
                else
                {
                    TxtPageNo.Text = "0";
                    TxtPageNo.ReadOnly = true;
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;

                }*/
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                TxtPageNo.Text = TotalPage.ToString();
               // TxtPageNo.Text = "1";
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";

                FillGrid("");



                txtSLocationCode.ForeColor = Color.Gray;
                txtSLocationCode.Text = "Press F1 For Choose";
                this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);
                txtSSupplierName.ForeColor = Color.Gray;
                txtSSupplierName.Text = "Press F1 For Choose";
                this.txtSSupplierName.Leave += new System.EventHandler(this.txtSSupplierName_Leave);
                this.txtSSupplierName.Enter += new System.EventHandler(this.txtSSupplierName_Enter);
                TxtSPoNo.ForeColor = Color.Gray;
                TxtSPoNo.Text = "Press F1 For Choose";
                this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
                this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);
                SW.SWRowHeaderNocomp(GrdSupplierPO);
                txtSLocationCode.Focus();

                TxtSItemCode.ForeColor = Color.Gray;
                TxtSItemCode.Text = "Press F1 For Choose";
                this.TxtSItemCode.Leave += new System.EventHandler(this.TxtSItemCode_Leave);
                this.TxtSItemCode.Enter += new System.EventHandler(this.TxtSItemCode_Enter);
                AutoComplete();
            }
            else
            {
                if (StrAction == "Cancel")
                {

                    // SW.SWCntrlsClear(this);
                    CmbFreight.SelectedIndex = 0;
                    CmbModeOfDis.SelectedIndex = 0;
                    CmbPOType.SelectedIndex = 0;
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    PnlSchedule.Visible = false;
                    AutoComplete();
                    // CodeGen();
                }
            }

        }

        private void TxtSupRefNo_Validated(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                String Tmpvar = "";
                Tmpvar = SW.SWGetTblFld("SupRefCode", "Tbl_POSupplierHd", "SupCode", txtSuppCode.Text, "Accyear", TxtAccYr.Text, "SupRefCode", TxtSupRefNo.Text);
                if (Tmpvar != "")
                {
                    if (MessageBox.Show("This Reference No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                    {
                        TxtSupRefNo.Clear();
                        TxtSupRefNo.Focus();
                    }
                }
            }

        }

        private void TxtSupRefDt_Validated(object sender, EventArgs e)
        {

            if (TxtSupRefDt.Text != "")
            {
                if (SW.EntryDtChkGrt("Supplier Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtSupRefDt.Text), "Purchase Order Date") == false)
                {
                    TxtSupRefDt.Text = "";
                    TxtSupRefDt.Focus();
                }
            }

        }

        private void TxtOurRefDt_Validated(object sender, EventArgs e)
        {

            //if (TxtOurRefDt.Text != "")
            //{
            //    if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
            //    {
            //        TxtOurRefDt.Text = "";
            //        TxtOurRefDt.Focus();
            //    }
            //}

        }

        private void TxtValidupto_Validated(object sender, EventArgs e)
        {

            if (TxtValidupto.Text != "")
            {
                if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                {
                    TxtValidupto.Text = "";
                    TxtValidupto.Focus();
                }
            }

        }



        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }

        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }

        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblF11.Visible = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblF11.Visible = false;

            }
        }

        private void FrmPOSupplier_Activated(object sender, EventArgs e)
        {

            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {

            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {

            SW.CheckDate(TxtFrom, TxtTo);

        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {

            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {

            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    SW.SWDate(keyascii, TxtFrom);
                    e.Handled = true;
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (SW.ValidateLeafYear(TxtTo) == false)
            {
                SW.CheckDate(TxtFrom, TxtTo);
            }
            else
            {
                MessageBox.Show("Invalid Date");
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }
        private void TxtTo_TextChanged(object sender, EventArgs e)
        {

        }

        private void DTP5_Validated(object sender, EventArgs e)
        {

            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }

        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            if (DTP5.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {

            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }

        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            if (DTP6.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
        }

        private void btnSchOk_Click(object sender, EventArgs e)
        {
            int selectedRow = GrdPOSupplier.Row;

            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());

            if (Math.Round(Convert.ToDouble(TxtOrderQty.Text)) == Math.Round(Convert.ToDouble(TxtTotSchQty.Text)))
            {
                GrdSchedule.Tag = "ON";
                if (SW.SWGridValidate(GrdSchedule))
                {
                    InnerDataDel(DtData1);
                    //  GrdPOSupplier.Rows.Count = 1;
                    int i = 0;
                    string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                    for (i = 0; i < GrdSchedule.RowCount - 1; i++)
                    {
                        DRow1 = DtData1.NewRow();
                        DRow1["PoNo"] = Convert.ToString(com);
                        DRow1["PurIndNo"] = Convert.ToString(GrdPOSupplier[selectedRow, 1]);
                        DRow1["ItemCode"] = Convert.ToString(GrdPOSupplier[selectedRow, 3]);
                        DRow1["ScheduleDate"] = Convert.ToDateTime(GrdSchedule.Rows[i].Cells[0].Value).ToString("dd/MM/yyyy");
                        DRow1["ScheduleQty"] = Convert.ToString(GrdSchedule.Rows[i].Cells[1].Value);
                        DRow1["RowNo"] = Convert.ToInt16(GrdPOSupplier.Row.ToString());
                        DRow1["SINO"] = Convert.ToInt32(i + 1);
                        DtData1.Rows.Add(DRow1);
                        DtAllocatesch = DtData1;
                        GrdPOSupplier.Focus();
                        //GrdPOSupplier.ColSel = true;
                        // GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[9];


                    }
                    PnlSchedule.SendToBack();
                    GrpHd.BringToFront();
                    GrbED.BringToFront();
                    GrbSalesTax.BringToFront();
                    GrbSubmit.BringToFront();
                    PnlSchedule.Visible = false;
                }
                else
                {
                    PnlSchedule.BringToFront();
                    GrpHd.SendToBack();
                    GrbED.SendToBack();
                    GrbSalesTax.SendToBack();
                    GrbSubmit.SendToBack();
                    PnlSchedule.Visible = true;
                }

            }
            else
            {
                MessageBox.Show("Schedule Quantity is MissMatch", SW.strCompanyName);
            }
        }


        private void InnerDataDel(DataTable DT1)
        {

            int selectedRow = GrdPOSupplier.Row;
            string InvNo = Convert.ToString(TxtLocationCode.Text + "" + txtPoNo.Text + "/" + TxtAccYr.Text);
            int j = 0;
            j = DT1.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string PurIndNo = Convert.ToString(GrdPOSupplier[selectedRow, 1]);
                    string ItemCode = Convert.ToString(GrdPOSupplier[selectedRow, 3]);
                    if (PurIndNo != "")
                    {
                        if ((DtData1.Rows[j - 1]["PoNo"].ToString() == InvNo && DtData1.Rows[j - 1]["PurIndNo"].ToString() == PurIndNo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                    }
                    else
                    {
                        if ((DtData1.Rows[j - 1]["PoNo"].ToString() == InvNo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                    }
                    j -= 1;
                }
            }

        }


        private void GrdSchedule_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdSchedule.CurrentRow.Cells[0].Value) != "")
            {
                GrdSchedule.CurrentRow.Cells[1].ReadOnly = false;
            }
            else
            {
                GrdSchedule.CurrentRow.Cells[1].ReadOnly = true;
            }

            if (!string.IsNullOrEmpty(Convert.ToString(GrdSchedule.CurrentRow.Cells[0].Value)))
            {

                for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdSchedule.Rows[i].Cells[0].Value)))
                    {

                        if (SW.EntryDtChk("Our Schedule Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(GrdSchedule.Rows[i].Cells[0].Value), "Purchase Order Date") == false)
                        {
                            GrdSchedule.CurrentRow.Cells[0].Value = "";

                        }
                    }
                }
            }

            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());

        }


        private void GrdSchedule_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (!string.IsNullOrEmpty(Convert.ToString(GrdSchedule.CurrentRow.Cells[0].Value)))
            {

                for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdSchedule.Rows[i].Cells[0].Value)))
                    {

                        if (SW.EntryDtChk("Our Schedule Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(GrdSchedule.Rows[i].Cells[0].Value), "Purchase Order Date") == false)
                        {
                            GrdSchedule.CurrentRow.Cells[0].Value = "";

                        }
                    }
                }
            }
            else
            {
                Double _GridAmount, _TotalAmt;
                _TotalAmt = 0;
                for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
                {
                    _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                    _TotalAmt = _TotalAmt + _GridAmount;
                }
                TxtTotSchQty.Text = (_TotalAmt.ToString());
            }
        }



        private void ScheduleCalc()
        {
            check();
            Double _GridAmount, _TotalAmt;
            _TotalAmt = 0.00;
            for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
            {
                _GridAmount = Convert.ToDouble(GrdSchedule.Rows[i].Cells[1].Value);
                _TotalAmt = _TotalAmt + _GridAmount;
            }
            TxtTotSchQty.Text = (_TotalAmt.ToString());
        }
        private void GrdSchedule_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdSchedule);
            }
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdSchedule.Rows.Insert(GrdSchedule.CurrentRow.Index, DataGrid);
            }
        }

        private void BtnSchCancel_Click(object sender, EventArgs e)
        {
            int selectedRow = GrdPOSupplier.Row;
            GrdPOSupplier[selectedRow, 10] = TxtTotSchQty.Text;
            GrdSchedule.Rows.Clear();
            PnlSchedule.SendToBack();
            GrpHd.BringToFront();
            GrbED.BringToFront();
            GrbSalesTax.BringToFront();
            GrbSubmit.BringToFront();
            PnlSchedule.Visible = false;
            CmbStatus.Text = "Pending";
            // GridPOSupplier.CurrentRow.Cells[9].Selected = true;
            // GridPOSupplier.CurrentCell = GridPOSupplier.CurrentRow.Cells[9];
        }

        private void txtExciseTaxName_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("ExciseTax");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);


        }

        private void txtSaleTaxName_DoubleClick(object sender, EventArgs e)
        {
            if (CmbSTType.Text != "Select" && CmbSTType.Text != "NIL")
            {
                Callsearch("SalesTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Choose the TaxType");
            }


        }

        private void txtSaleTaxName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                if (CmbSTType.Text != "Select" && CmbSTType.Text != "NIL")
                {
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Choose the TaxType");
                }

            }

        }

        private void txtSaleTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar.ToString() != "\r")
            {
                MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                if (CmbSTType.Text != "Select" && CmbSTType.Text != "NIL")
                {
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Choose the TaxType");
                }

            }
        }

        private void txtExciseTaxName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ExciseTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
        }

        private void txtExciseTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar.ToString() != "\r")
            {
                MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                Callsearch("ExciseTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void txtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdSchedule_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void GrdSchedule_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void TxtDelivery_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ToLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDelivery_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(label3, LblF12, 0);
            }
        }

        private void TxtDelivery_KeyDown(object sender, KeyEventArgs e)
        {


            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ToLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtDelivery_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ToLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void CmbPOType_SelectedIndexChanged(object sender, EventArgs e)
        {

            //if (Approve != "1")
            //{
            if (CmbPOType.Text.ToUpper() == "IMPORT")
            {
                GrpCurrency.Visible = true;
                GrpCurrency.BringToFront();
                txtCurrencyCode.Clear();
            }
            else
            {
                GrpCurrency.Visible = false;
            }

            if (CmbPOType.Text == "DOMESTIC")
            {

                DataTable dt45 = new DataTable();
                dt45 = BL.POSupplierSelect("MaterialType", "", "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);
                if (dt45.Rows.Count > 0)
                {
                    CmbMatType.Items.Clear();
                    CmbMatType.Items.Add("Select");
                    for (int i = 0; i < dt45.Rows.Count; i++)
                    {
                        CmbMatType.Items.Add(dt45.Rows[i]["MainGroupName"].ToString());
                    }
                    //CmbMatType.Enabled = true;
                    CmbMatType.Text = "Select";                    
                }
            }

            if (CmbPOType.Text == "IMPORT")
            {

                DataTable dt45 = new DataTable();
                dt45 = BL.POSupplierSelect("MaterialType", "", "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);
                if (dt45.Rows.Count > 0)
                {
                    CmbMatType.Items.Clear();
                    CmbMatType.Items.Add("Select");
                    for (int i = 0; i < dt45.Rows.Count; i++)
                    {
                        CmbMatType.Items.Add(dt45.Rows[i]["MainGroupName"].ToString());
                    }
                    //CmbMatType.Enabled = true;
                    CmbMatType.Text = "Select";                   
                }
            }

            if (CmbPOType.Text == "ASSET")
            {
                CmbMatType.Refresh();
                CmbMatType.Items.Clear();
                CmbMatType.Items.Add("Select");
                CmbMatType.Items.Add("ASSETS");
                //CmbMatType.Enabled = true;
                CmbMatType.Text = "Select";                
            }
            // TxtPoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            // }
        }


        private void txtCurrencyCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Currency");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);
        }

        private void txtCurrencyCode_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(txtCurrencyCode, LblHlpCurrency, 0);
        }

        private void txtCurrencyCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Currency");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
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

        private void txtCurrencyCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Currency");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;

        }

        private void txtCurrencyCode_Leave(object sender, EventArgs e)
        {
            LblHlpCurrency.Visible = false;
        }


        private void GrdSchedule_Validated(object sender, EventArgs e)
        {
            for (int i = 0; i < GrdSchedule.Rows.Count - 1; i++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdSchedule.Rows[i].Cells[0].Value)))
                {
                    if (SW.EntryDtChk("Schedule Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(GrdSchedule.Rows[i].Cells[0].Value.ToString()), "Purchase Order Date") == false)
                    {
                        GrdSchedule.Rows[i].Cells[0].Value = "";

                    }
                }
            }


        }

        private void CmbMatType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbPOType.Text == "DOMESTIC")
            {

                DataTable dt45 = new DataTable();
                dt45 = BL.POSupplierSelect("MaterialType", "", "", "", "", "", "", "", "", "", "",TxtSItemCode.Text);

            }
        }

        private void CmbMatType_Enter(object sender, EventArgs e)
        {
            //ComboValidate();
        }

        private void CmbMatType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            txtSLocationCode.Clear();
            txtSLocationName.Clear();

        }

        private void txtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                txtSLocationCode.Clear();
                txtSLocationName.Clear();
            }

        }

        private void txtSLocationCode_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("SLocation");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);

        }

        private void txtSSupplierName_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("SSupplier");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);

        }

        private void txtSSupplierName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void txtSSupplierName_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            TxtSSuppCode.Text = "";
            txtSSupplierName.Text = "";
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            SFill("");
            Emp1();
        }

        private void SFill(String Type)
        {


            //GrdSupplierPO.Rows.Count = 1;
            DataTable dt = new DataTable();

            if (Type != "ShowAll")
            {
                dt = BL.POSupplierSelect("TextChanged", TxtSPoNo.Text, txtSLocationCode.Text, txtSSupplierName.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "", "", comboBox1.Text,TxtSItemCode.Text);
            }
            else
            {
                dt = BL.POSupplierSelect("FillGrid1", "", "", MdlAuto.StrUserName, "", "", MdlAuto.StrAccYear, "", CurrentPageIndex.ToString(), CmbPageSize.Text, "", TxtSItemCode.Text);
            }


            if (dt.Rows.Count > 0)
            {
                GrdSupplierPO.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdSupplierPO);
            }
            if (dt.Rows.Count == 0)
            {
                GrdSupplierPO.DataSource = dt;
                GrdSupplierPO.Refresh();
            }
               /* for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSupplierPO.Rows.Add();
                    GrdSupplierPO[i + 1, 1] = dt.Rows[i]["PoNo"].ToString();
                    GrdSupplierPO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                    GrdSupplierPO[i + 1, 3] = dt.Rows[i]["SupplierCode"].ToString();
                    GrdSupplierPO[i + 1, 4] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SupplierCode"].ToString());
                    GrdSupplierPO[i + 1, 5] = dt.Rows[i]["ItemCode"].ToString();
                    GrdSupplierPO[i + 1, 6] = dt.Rows[i]["LocationCode"].ToString();
                    GrdSupplierPO[i + 1, 7] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                    GrdSupplierPO[i + 1, 8] = SW.SWGet_Name("Status", "Tbl_POSupplierHd", "PoNo", dt.Rows[i]["PoNo"].ToString());
                }*/
            
           
        }

        private void Emp()
        {
            if (txtSLocationCode.Text == "Press F1 For Choose")
            {
                txtSLocationCode.Text = "";
            }
            if (txtSSupplierName.Text == "Press F1 For Choose")
            {
                txtSSupplierName.Text = "";
            }
            if (TxtSPoNo.Text == "Press F1 For Choose")
            {
                TxtSPoNo.Text = "";
            }
            if (TxtSItemCode.Text == "Press F1 For Choose")
            {
                TxtSItemCode.Text = "";
            }
        }

        private void Emp1()
        {
            if (txtSLocationCode.Text == "")
            {
                txtSLocationCode.ForeColor = Color.Gray;
                txtSLocationCode.Text = "Press F1 For Choose";
                this.txtSLocationCode.Leave += new System.EventHandler(this.txtSLocationCode_Leave);
                this.txtSLocationCode.Enter += new System.EventHandler(this.txtSLocationCode_Enter);

            }
            if (txtSSupplierName.Text == "")
            {
                txtSSupplierName.ForeColor = Color.Gray;
                txtSSupplierName.Text = "Press F1 For Choose";
                this.txtSSupplierName.Leave += new System.EventHandler(this.txtSSupplierName_Leave);
                this.txtSSupplierName.Enter += new System.EventHandler(this.txtSSupplierName_Enter);

            }
            if (TxtSPoNo.Text == "")
            {
                TxtSPoNo.ForeColor = Color.Gray;
                TxtSPoNo.Text = "Press F1 For Choose";
                this.TxtSPoNo.Leave += new System.EventHandler(this.TxtSPoNo_Leave);
                this.TxtSPoNo.Enter += new System.EventHandler(this.TxtSPoNo_Enter);
            }
            if (TxtSItemCode.Text == "")
            {
                TxtSItemCode.ForeColor = Color.Gray;
                TxtSItemCode.Text = "Press F1 For Choose";
                this.TxtSItemCode.Leave += new System.EventHandler(this.TxtSItemCode_Leave);
                this.TxtSItemCode.Enter += new System.EventHandler(this.TxtSItemCode_Enter);
            }

        }
        private void txtSLocationCode_Enter(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text == "Press F1 For Choose")
            {
                txtSLocationCode.Text = "";
                txtSLocationCode.ForeColor = Color.Gray;
            }
        }

        private void txtSLocationCode_Leave(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text.Length == 0)
            {
                txtSLocationCode.Text = "Press F1 For Choose";
                txtSLocationCode.ForeColor = Color.Gray;
            }
        }

        private void txtSSupplierName_Enter(object sender, EventArgs e)
        {
            if (txtSSupplierName.Text == "Press F1 For Choose")
            {
                txtSSupplierName.Text = "";
                txtSSupplierName.ForeColor = Color.Gray;
            }
        }

        private void txtSSupplierName_Leave(object sender, EventArgs e)
        {
            if (txtSSupplierName.Text.Length == 0)
            {
                txtSSupplierName.Text = "Press F1 For Choose";
                txtSSupplierName.ForeColor = Color.Gray;
            }
        }

        private void GrdPOSupplier_Click(object sender, EventArgs e)
        {
            if (GrdPOSupplier.ColSel == 13 || GrdPOSupplier.ColSel == 14)
            {
                ChkOrdQty();
                SubTotal();
            }
            if (GrdPOSupplier.ColSel == 14 || GrdPOSupplier.ColSel == 15)
            {
                ChkOrdQty();
                SubTotal();
            }

        }

        private void GrdPOSupplier_Enter(object sender, EventArgs e)
        {
            //GrdPOSupplier.Select(1,1); 
        }

        private void GrdPOSupplier_KeyDown(object sender, KeyEventArgs e)
        {
            if (ChkOpenPo.Checked == true)
            {
                GrdPOSupplier.Tag = "OOSSOOOOOOSNOOOOOOOOOOOOOOOOOOOOOOOOOOOO";
            }
            else
            {
                GrdPOSupplier.Tag = "OOSSOOOOONSNNOOOOOOOOOOOOOOOOOOOOOOOOOOO";
            }
            int selectedRow = GrdPOSupplier.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdPOSupplier, GrdPOSupplier.Cols.Count, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdPOSupplier.ColSel == 1)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("PurInd");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (GrdPOSupplier.ColSel == 3)
                {
                    if (CmbPOType.Text != "" && txtSuppCode.Text != "")
                    {

                        Callsearch("VendorItemMap");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Please Select Po Type and Supplier Code");
                    }

                }
                else if (GrdPOSupplier.ColSel == 7)
                {
                    //if (ChkOpenPo.Checked == false)

                    if (Convert.ToString(GrdPOSupplier[selectedRow, 3]) != "")
                    {
                        Callsearch("CommonItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                        FrmV.ShowDialog(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    InnerDataDel(DtData1);
                    SW.C1RowDelete(GrdPOSupplier);
                }
            }


            if (GrdPOSupplier.ColSel == 9 || GrdPOSupplier.ColSel == 8 || GrdPOSupplier.ColSel == 10 || GrdPOSupplier.ColSel == 11)
            {
                ChkOrdQty();
            }
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdPOSupplier);

            }

            //if (GrdPOSupplier.ColSel == 9)
            //{
            //    if (StrAction == "Save")
            //    {

            //        if (!string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectedRow, 1])))
            //        {
            //            if ((Convert.ToDouble(GrdPOSupplier[selectedRow, 8])) < (Convert.ToDouble(GrdPOSupplier[selectedRow, 9])))
            //            {

            //                MessageBox.Show("Required Quantity should not be grater then Order Quantity:", SW.strCompanyName);
            //                GrdPOSupplier[selectedRow, 9] = "0.00";

            //            }
            //        }

            //    }
            //}
            //else
            //{
            //    if ((GrdPOSupplier.ColSel == 10) && e.KeyCode == Keys.Enter)
            //    {
            //        if (Convert.ToString(GrdPOSupplier[selectedRow, 3]) != "" && Convert.ToString(GrdPOSupplier[selectedRow, 4]) != "" && Convert.ToString(GrdPOSupplier[selectedRow, 9]) != "" && Convert.ToDouble(GrdPOSupplier[selectedRow, 9]) > 0)
            //        {
            //            PnlSchedule.Visible = true;
            //            PnlSchedule.BringToFront();
            //            GrpHd.SendToBack();
            //            GrbED.SendToBack();
            //            GrbSalesTax.SendToBack();
            //            GrbSubmit.SendToBack();
            //            GrdSchedule.Focus();
            //            TxtItemcode.Text = (GrdPOSupplier[selectedRow, 3]).ToString();
            //            TxtItemName.Text = (GrdPOSupplier[selectedRow, 4]).ToString();
            //            TxtOrderQty.Text = (GrdPOSupplier[selectedRow, 9]).ToString();

            //            GrdSchedule.Rows.Clear();

            //            if (DtData1.Rows.Count >= 1)
            //            {
            //                GrdSchedule.Rows.Clear();
            //                int intCount = DtData1.Rows.Count;
            //                int intRow;
            //                intRow = 0;
            //                if (intCount > 0)
            //                {
            //                    //if (!string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value)) && !string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value)))
            //                    //{
            //                    string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
            //                    for (int i = 0; i <= intCount - 1; i++)
            //                    {
            //                        if (Convert.ToString(GrdPOSupplier[selectedRow, 1]) != "")
            //                        {
            //                            if ((DtData1.Rows[i]["PurIndNo"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 1].ToString())) && (DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 3])) && (DtData1.Rows[i]["PoNo"].ToString() == com))
            //                            {
            //                                GrdSchedule.Rows.Add();
            //                                GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
            //                                GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
            //                                intRow++;
            //                            }
            //                        }
            //                        else
            //                        {
            //                            if ((DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow,3])) && (DtData1.Rows[i]["PoNo"].ToString() == com))
            //                            {
            //                                GrdSchedule.Rows.Add();
            //                                GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
            //                                GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
            //                                intRow++;
            //                            }
            //                        }
            //                    }
            //                    ScheduleCalc();
            //                }
            //                //}
            //            }
            //        }
            //    }
            //}
            SW.SWRowHeaderNocomp(GrdPOSupplier);
            // SW.SWRowHeaderNo(GrdPOSupplier);
        }

        private void GrdPOSupplier_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
            lblhelp2.Visible = false;
            lblRowIns.Visible = false;
            lblrowDelete.Visible = false;
        }

        private void GrdPOSupplier_KeyPress(object sender, KeyPressEventArgs e)
        {

            int selectedRows = GrdPOSupplier.Row;
            if (GrdPOSupplier.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("PurInd");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                }
            }
            if (GrdPOSupplier.ColSel == 3)
            {


                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (CmbPOType.Text != "" && txtSuppCode.Text != "")
                    {
                        Callsearch("VendorItemMap");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Please Select Po Type and Supplier Code");
                    }
                }
            }
            if (GrdPOSupplier.ColSel == 7)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (Convert.ToString(GrdPOSupplier[selectedRows, 3]) != "")
                    {
                        Callsearch("CommonItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                        FrmV.ShowDialog(this);
                    }
                }
            }
            //if (GrdPOSupplier.ColSel== 9 && e.KeyChar != (int)Keys.Escape && e.KeyChar == (int)Keys.Enter)
            //{
            //    if ((Convert.ToString(GrdPOSupplier[selectedRows, 1]) != "" || Convert.ToString(GrdPOSupplier[selectedRows, 3]) != "") && Convert.ToDouble(GrdPOSupplier[selectedRows, 9]) > 0)
            //    {
            //        PnlSchedule.BringToFront();
            //        GrpHd.SendToBack();
            //        GrbED.SendToBack();
            //        GrbSalesTax.SendToBack();
            //        GrbSubmit.SendToBack();
            //        TxtItemcode.Text = (GrdPOSupplier[selectedRows, 3]).ToString();
            //        TxtItemName.Text = (GrdPOSupplier[selectedRows, 4]).ToString();
            //        TxtOrderQty.Text = (GrdPOSupplier[selectedRows, 9]).ToString();
            //    }
            //}

        }

        private void GrdPOSupplier_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            check();
            int selectedRow = GrdPOSupplier.Row;
            String Uom = "", PurchaseUom = "";
            if (GrdPOSupplier.ColSel == 19)
            {
                if (Convert.ToDouble(GrdPOSupplier[selectedRow, 19]) > 100)
                {

                    MessageBox.Show("Discount Percentage should not be greater then 100:", SW.strCompanyName);
                    GrdPOSupplier[selectedRow, 19] = "0.00";
                }
            }
            if (GrdPOSupplier.ColSel == 22)
            {
               
                if (Convert.ToDouble(GrdPOSupplier[selectedRow, 22]) > 100)
                {
                    MessageBox.Show("Tax Percentage should not be greater then 100:", SW.strCompanyName);
                    GrdPOSupplier[selectedRow, 22] = "0.00";
                }
            }

            if (GrdPOSupplier.ColSel == 10)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectedRow, 1])))
                {

                    DataSet DS = new DataSet();
                    DS = BL.Purchasesettingscreenselectdt("selectExcess", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["PurchaseindPOExcess"]) == "Yes")
                        {

                        }
                        else
                        {

                            Uom = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdPOSupplier[selectedRow, 3]));
                            PurchaseUom = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdPOSupplier[selectedRow, 3]));

                            if (Uom != PurchaseUom)
                            {

                          
                            }
                            else


                            if ((Convert.ToDouble(GrdPOSupplier[selectedRow, 9])) < (Convert.ToDouble(GrdPOSupplier[selectedRow, 10])))
                            {

                                MessageBox.Show("Required Quantity should not be greater then Order Quantity:", SW.strCompanyName);
                                GrdPOSupplier[selectedRow, 10] = "0.00";
                            }
                        }
                    }
                    else
                    {
                        if ((Convert.ToDouble(GrdPOSupplier[selectedRow, 9])) < (Convert.ToDouble(GrdPOSupplier[selectedRow, 10])))
                        {

                            MessageBox.Show("Required Quantity should not be greater then Order Quantity:", SW.strCompanyName);
                            GrdPOSupplier[selectedRow, 10] = "0.00";
                        }
                    }

                   
                    //else
                    //{
                    //    TxtItemcode.Text = Convert.ToString(GrdPOSupplier[selectedRow, 3]);
                    //    TxtItemName.Text = Convert.ToString(GrdPOSupplier[selectedRow, 4]);
                    //    TxtOrderQty.Text = Convert.ToString(GrdPOSupplier[selectedRow, 9]);
                    //    PnlSchedule.Visible = true;
                    //    PnlSchedule.BringToFront();
                    //    GrpHd.SendToBack();
                    //    GrbED.SendToBack();
                    //    GrbSalesTax.SendToBack();
                    //    GrbSubmit.SendToBack();

                    //    GrdSchedule.Rows.Clear();
                    //    GrdSchedule.Focus();

                    //    if (DtData1.Rows.Count >= 1)
                    //    {
                    //        GrdSchedule.Rows.Clear();
                    //        int intCount = DtData1.Rows.Count;

                    //        int intRow;
                    //        intRow = 0;
                    //        if (intCount > 0)
                    //        {
                    //            ////if (!string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value)) && !string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value)))
                    //            ////{
                    //            string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                    //            for (int i = 0; i <= intCount - 1; i++)
                    //            {
                    //                if (DtData1.Rows[i]["PurIndNo"].ToString() != "")
                    //                {
                    //                    if (((DtData1.Rows[i]["PoNo"].ToString() == com) && (DtData1.Rows[i]["PurIndNo"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 1])) && (DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 3]))))
                    //                    {
                    //                        GrdSchedule.Rows.Add();
                    //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                    //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                    //                        intRow++;
                    //                    }
                    //                }
                    //                else
                    //                {
                    //                    if (((DtData1.Rows[i]["PoNo"].ToString() == com) && (DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 3]))))
                    //                    {
                    //                        GrdSchedule.Rows.Add();
                    //                        GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                    //                        GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                    //                        intRow++;
                    //                    }
                    //                }
                    //            }
                    //            ScheduleCalc();

                    //            ////}
                    //        }
                    //    }
                    //}
                }
                if (CmbType.Text == "Against Internal Order")
                {

                    //String Uom = "", PurchaseUom = "", A = "", B = "";
                    //Double Weight = 0,QtyinWeight,QtyinWeight1, QtyinWeight2 = 0;

                    //Uom = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdPOSupplier[selectedRow, 3]));
                    //PurchaseUom = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdPOSupplier[selectedRow, 3]));


                    //A = SW.SWGet_Name("QtyinWeight", "T001_ToolBomDT", "MaterialCode", Convert.ToString(GrdPOSupplier[selectedRow, 3]));
                    //B = SW.SWGet_Name("QtyinWeight", "T001_ToolBomDT", "ItemCode", Convert.ToString(GrdPOSupplier[selectedRow, 3]));
                    //if (A != "")
                    //{
                    //    QtyinWeight = (Convert.ToDouble(A)+((0.1)*Convert.ToDouble(A)));
                    //}
                    //else
                    //{
                    //    QtyinWeight = 0;
                    //}
                    //if (B != "")
                    //{
                    //    QtyinWeight1 = (Convert.ToDouble(B) + ((0.1) * Convert.ToDouble(B)));
                    //}
                    //else
                    //{
                    //    QtyinWeight1 = 0;
                    //}

                    //QtyinWeight2 = QtyinWeight + QtyinWeight1;
                    //if (Uom == PurchaseUom)
                    //{
                    //    //if ((Convert.ToDouble(GrdPOSupplier[selectedRow, 8])) < (Convert.ToDouble(GrdPOSupplier[selectedRow, 9])))
                    //    //{

                    //    //    MessageBox.Show("Required Quantity should not be greater then Order Quantity:", SW.strCompanyName);
                    //    //    GrdPOSupplier[selectedRow, 9] = "0.00";
                    //    //}
                    //}
                    //else
                    //{
                    //    if (Convert.ToDouble(QtyinWeight2) < (Convert.ToDouble(GrdPOSupplier[selectedRow, 9])))
                    //    {
                    //        MessageBox.Show("Required Quantity should not be greater then Order Quantity:", SW.strCompanyName);
                    //        GrdPOSupplier[selectedRow, 9] = "0.00";
                    //    }
                    //}

                }
                //else
                //{
                //    //if (GridPOSupplier.CurrentRow.Cells[0].Value != "" && GridPOSupplier.CurrentRow.Cells[1].Value != "" && GridPOSupplier.CurrentRow.Cells[0].Value != null && GridPOSupplier.CurrentRow.Cells[1].Value != null && (GridPOSupplier.CurrentCell.ColumnIndex == 4))
                //    if ((!string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectedRow, 1])) || !string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectedRow, 3]))) && (GrdPOSupplier.ColSel == 9))
                //    {
                //        if (Convert.ToDouble(GrdPOSupplier[selectedRow, 9]) > 0)
                //        {
                //            PnlSchedule.Visible = true;
                //            PnlSchedule.BringToFront();
                //            GrpHd.SendToBack();
                //            GrbED.SendToBack();
                //            GrbSalesTax.SendToBack();
                //            GrbSubmit.SendToBack();
                //            TxtItemcode.Text = (GrdPOSupplier[selectedRow, 3]).ToString();
                //            TxtItemName.Text = (GrdPOSupplier[selectedRow, 4]).ToString();
                //            TxtOrderQty.Text = (GrdPOSupplier[selectedRow, 9]).ToString();

                //            GrdSchedule.Rows.Clear();
                //            GrdSchedule.Focus();

                //            if (DtData1.Rows.Count >= 1)
                //            {
                //                GrdSchedule.Rows.Clear();
                //                int intCount = DtData1.Rows.Count;

                //                int intRow;
                //                intRow = 0;
                //                if (intCount > 0)
                //                {
                //                    ////if (!string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[0].Value)) && !string.IsNullOrEmpty(Convert.ToString(GridPOSupplier.CurrentRow.Cells[2].Value)))
                //                    ////{
                //                    string com = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                //                    for (int i = 0; i <= intCount - 1; i++)
                //                    {
                //                        if (DtData1.Rows[i]["PurIndNo"].ToString() != "")
                //                        {
                //                            if (((DtData1.Rows[i]["PoNo"].ToString() == com) && (DtData1.Rows[i]["PurIndNo"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 1])) && (DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 3]))))
                //                            {
                //                                GrdSchedule.Rows.Add();
                //                                GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                //                                GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                //                                intRow++;
                //                            }
                //                        }
                //                        else
                //                        {
                //                            if (((DtData1.Rows[i]["PoNo"].ToString() == com) && (DtData1.Rows[i]["ItemCode"].ToString() == Convert.ToString(GrdPOSupplier[selectedRow, 3]))))
                //                            {
                //                                GrdSchedule.Rows.Add();
                //                                GrdSchedule.Rows[intRow].Cells[0].Value = Convert.ToDateTime(DtData1.Rows[i]["ScheduleDate"].ToString()).ToString("dd/MM/yyyy");
                //                                GrdSchedule.Rows[intRow].Cells[1].Value = DtData1.Rows[i]["ScheduleQty"].ToString();
                //                                intRow++;
                //                            }
                //                        }
                //                    }
                //                    ScheduleCalc();

                //                    ////}
                //                }
                //            }
                //        }
                //    }
                //}
            }
            SubTotal();
          
            //GSTCalculation();
        }

        private void GrdPOSupplier_Validated(object sender, EventArgs e)
        {
            SubTotal();
            //GSTCalculation();
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {

            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            SW.SWGetUserLocation(MdlAuto.StrUserName, txtSLocationCode, txtSLocationName);
            FillGrid("");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("");
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid("");
                }
            }
            else
            {
                MessageBox.Show("Page Number Should Not be Empty");
            }

        }
        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.POSupplierSelect("FillGrid1", "", "", MdlAuto.StrUserName, "", "", MdlAuto.StrAccYear, "", "", "", "",TxtSItemCode.Text);
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdSupplierPO.Rows.Count > 1)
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
            if (GrdSupplierPO.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }

        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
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
            FillGrid("");
            TxtPageNo_Validated("", e);
            txtSLocationCode.Focus();
        }

        private void txtCurrencyValue_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(txtCurrencyValue.Text, e);
        }

        private void TxtSTPer_KeyPress_1(object sender, KeyPressEventArgs e)
        {

        }


        private void CmbMatType_MouseDown(object sender, MouseEventArgs e)
        {

            ComboValidate();
        }

        private void ComboValidate()
        {
            if (CmbPOType.Text == "Select")
            {
                CmbMatType.Items.Clear();
                CmbMatType.Refresh();
                MessageBox.Show("Select The Purchase Order Type");

            }

        }

        private void CmbMatType_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape || e.KeyCode == Keys.ShiftKey || e.KeyCode == Keys.Tab)
            {
                e.Handled = true;

            }
            else
            {
                ComboValidate();
            }

        }

        private void GrdPOSupplier_EnterCell(object sender, EventArgs e)
        {
            int selectedRow = GrdPOSupplier.Row;
            if (selectedRow != -2)
            {
                if (ShowRecord != "Cancel")
                {
                    if (GrdPOSupplier.ColSel == 10)
                    {

                        //GrdPOSupplier[selectedRow, 13] = Convert.ToString(GrdPOSupplier[selectedRow, 11]);
                        //SubTotal();
                        //GrdPOSupplier[selectedRow, 14] = Convert.ToString(GrdPOSupplier[selectedRow, 12]);

                        ChkOrdQty();
                        SubTotal();
                    }
                    if (GrdPOSupplier.ColSel == 14 || GrdPOSupplier.ColSel == 15)
                    {
                        ChkOrdQty();
                        SubTotal();
                    }

                    if (GrdPOSupplier.ColSel == 1)
                    {
                        //if (ChkOpenPo.Checked == false)
                        {
                            lblhelp1.Visible = true;
                        }
                    }
                    if (GrdPOSupplier.ColSel == 7 && Convert.ToString(GrdPOSupplier[selectedRow, 7]) == "")
                    {
                        lblhelp1.Visible = true;
                    }
                    if (GrdPOSupplier.ColSel == 1 && Convert.ToString(GrdPOSupplier[selectedRow, 1]) == "")
                    {
                        lblhelp1.Visible = true;
                    }
                    if (GrdPOSupplier.ColSel == 3 && Convert.ToString(GrdPOSupplier[selectedRow, 3]) == "")
                    {
                        lblhelp1.Visible = true;
                    }
                    lblRowIns.Visible = true;
                    if (GrdPOSupplier.Rows.Count > 1)
                    {
                        lblrowDelete.Visible = true;
                    }
                    else
                    {
                        lblrowDelete.Visible = false;
                    }

                }
            }
        }

        private void GrdPOSupplier_LeaveCell(object sender, EventArgs e)
        {
            int selectdRow = GrdPOSupplier.Row;

            if (selectdRow != -2)
            {
                if (ShowRecord != "Cancel")
                {
                    //if (GrdPOSupplier.ColSel == 11)
                    //{
                    //GrdPOSupplier[selectdRow, 13] = Convert.ToString(GrdPOSupplier[selectdRow, 11]);
                    //SubTotal();
                    //GrdPOSupplier[selectdRow, 14] = Convert.ToString(GrdPOSupplier[selectdRow, 12]);
                    //}

                    ChkOrdQty();
                    SubTotal();


                    //if (GrdPOSupplier.ColSel == 9)
                    //{
                    //    if (StrAction == "Save")
                    //    {
                    //        if (!string.IsNullOrEmpty(Convert.ToString(GrdPOSupplier[selectdRow, 1])))
                    //        {
                    //            if ((Convert.ToDouble(GrdPOSupplier[selectdRow, 8])) < (Convert.ToDouble(GrdPOSupplier[selectdRow, 9])))
                    //            {

                    //                MessageBox.Show("Required Quantity should not be grater then Order Quantity:", SW.strCompanyName);
                    //                GrdPOSupplier[selectdRow, 9] = "0.00";


                    //            }
                    //        }

                    //    }
                    //}

                    if (GrdPOSupplier.ColSel == 13 || GrdPOSupplier.ColSel == 14)
                    {
                        ChkOrdQty();
                        SubTotal();
                    }
                    //}

                    if (GrdPOSupplier.ColSel == 10)
                    {
                        ChkStockQty();
                    }
                    if (GrdPOSupplier.ColSel == 22)
                    {
                        //GSTCalculation();

                    }
                    lblhelp1.Visible = false;
                    lblhelp2.Visible = false;
                    lblRowIns.Visible = false;
                    lblrowDelete.Visible = false;
                }
            }

        }

        private void TxtDelivery_Enter_1(object sender, EventArgs e)
        {
            LblHelpName.Visible = true;
        }

        private void TxtDelivery_Leave(object sender, EventArgs e)
        {
            LblHelpName.Visible = false;
        }

        private bool ChkInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            try
            {
                DTMain.Columns.Add(new DataColumn("PurchaseIndentNote", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));

                for (int i = 1; i < GrdPOSupplier.Rows.Count; i++)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["PurchaseIndentNote"] = Convert.ToString(GrdPOSupplier[i, 1]);
                    DRow1["ItemCode"] = Convert.ToString(GrdPOSupplier[i, 3]);
                    DRow1["ReceivedQty"] = Convert.ToDouble(GrdPOSupplier[i, 9]);
                    DTMain.Rows.Add(DRow1);
                }

                if (DtData1.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i]["PurchaseIndentNote"].ToString() != "" && DTMain.Rows[i]["ItemCode"].ToString() != "")
                        {
                            if (ChkInnerQtyLinq(DTMain, i, ChkQty) == false)
                            {
                                return false;
                            }

                        }
                        else if (DTMain.Rows[i]["PurchaseIndentNote"].ToString() == "" && DTMain.Rows[i]["ItemCode"].ToString() != "")
                        {
                            if (ChkInnerQtyLinq(DTMain, i, ChkQty) == false)
                            {
                                return false;
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Schedule date and schedule qty should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                    return false;
                }
                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return ChkQty;
        }


        private bool ChkInnerQtyLinq(DataTable DTMain, int i, bool ChkQty)
        {
            var Results = from row in DtData1.AsEnumerable()
                          where ((row.Field<string>("PurIndNo") == DTMain.Rows[i]["PurchaseIndentNote"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                var newSort = from row in DtData1.AsEnumerable()
                              where ((row.Field<string>("PurIndNo") == DTMain.Rows[i]["PurchaseIndentNote"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                              group row by new { PurIndNo = row.Field<string>("PurIndNo"), ItemCode = row.Field<string>("ItemCode") } into grp
                              select new
                              {
                                  PurchaseIndentNote = grp.Key.PurIndNo,
                                  ItemCode = grp.Key.ItemCode,
                                  ScheduleQty = grp.Sum(r => r.Field<double>("ScheduleQty"))
                              };


                DataTable dt = new DataTable();
                dt.Columns.Add("PurchaseIndentNote", typeof(string));
                dt.Columns.Add("ItemCode", typeof(string));
                dt.Columns.Add("ScheduleQty", typeof(double));

                foreach (var item in newSort)
                {
                    dt.Rows.Add(item.PurchaseIndentNote, item.ItemCode, item.ScheduleQty);
                }

                if (DTMain.Rows[i]["ReceivedQty"].ToString() != dt.Rows[0]["ScheduleQty"].ToString())
                {
                    int k = i + 1;
                    MessageBox.Show("Schedule qty is Mismatched in Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                    return false;
                }

            }
            else
            {
                int k = i + 1;
                MessageBox.Show("Schedule date and schedule qty should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                ChkQty = false;
                return false;
            }

            return ChkQty;

        }

        private void GrdPOSupplier_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (GrdPOSupplier.MouseRow > 0 && GrdPOSupplier.MouseCol > 0)
            {
                if (GrdPOSupplier.ColSel == 7)
                {
                    int selectedRow = GrdPOSupplier.Row;

                    if (Convert.ToString(GrdPOSupplier[selectedRow, 3]) != "")
                    {

                        Callsearch("CommonItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                        FrmV.ShowDialog(this);
                    }
                }
                if (GrdPOSupplier.ColSel == 3)
                {
                    int selectedRow = GrdPOSupplier.Row;
                    if (Convert.ToString(GrdPOSupplier[selectedRow, 1]) == "")
                    {
                        if (CmbPOType.Text != "Select" && txtSuppCode.Text != "")
                        {

                            Callsearch("VendorItemMap");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Please Select Po Type and Supplier Code");
                        }
                    }
                }
                if (GrdPOSupplier.ColSel == 1)
                {
                    {
                        Callsearch("PurInd");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                        FrmV.ShowDialog(this);
                    }
                }
            }

        }

        private void GrdSupplierPO_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = GrdSupplierPO.Row;

            if (GrdSupplierPO.MouseRow > 0)
            {
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(GrdSupplierPO[CurrentRow, 1]) != "")
                    {
                        if (GrdSupplierPO.ColSel == 10)
                        {
                            SW.SetFunctionalrights("Purchase", "Purchase Order GST");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            TxtLocationCode.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 6]);
                            TxtLocationName.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 7]);
                            string sp = (Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            string[] sps;
                            ChkPOClose.Visible = true;
                            sps = sp.Split("/".ToCharArray());
                            txtPoNo.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 1]).Substring(sps[0].Length - 9, 9);
                            //txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                            TxtAccYr.Text = sps[1];
                            txtSuppCode.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 3]);
                            TxtSuppName.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 4]);
                            DisplayHeaderTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            string s = TxtPackFwdAmt.Text;
                            string s1 = TxtOtherCharges.Text;
                            DisplayDtTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));

                            DisplayScheduleTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            ChkPreClose.Visible = true;
                            TbCtrlSuppPo.SelectedTab = Add;
                            TxtLocationCode.Focus();
                            TxtPackFwdAmt.Text = s;
                            TxtOtherCharges.Text = s1;
                            //ChkWithSchedule.Enabled = true;
                            SW.SWFormButtonStatus(this, "Update");
                            GrdSupplierPO.Col = 1;
                        }
                        else if (GrdSupplierPO.ColSel == 11)
                        {
                            SW.SetFunctionalrights("Purchase", "Purchase Order GST");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if ((SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierHd", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "Status", "Approved", "Purchase Order Approval")) == false)
                            {
                                return;
                            }
                            if (SW.ChkReverseData("This Purchase Order No", "Tbl_GrnSchedule", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "Supplier GRN"))
                            {
                                if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierAmdHd", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "Purchase Order Amendment"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        FrmPOSupplier_Activated("", e);
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.POSupplierSelect("Delete", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "", "", "", MdlAuto.StrUserName, "", "", "",TxtSItemCode.Text);
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        GrdSupplierPO.Col = 1;

                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            ClearData();
                                            TxtSPoNo.Clear();
                                            if (GrdSupplierPO.Rows.Count > 1)
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = false;
                                            }
                                            else
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = true;

                                            }
                                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                            TxtPageNo.Text = "1";
                                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                            FillGrid("");
                                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);

                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }
                                    GrdSupplierPO.Col = 1;
                                }
                            }
                        }
                        //else if (GrdPOSupplier.ColSel == 1)
                        //{
                        //    SW.SWRowHeaderNocomp(GrdSupplierPO);
                        //}
                    }
                }
            }
        }

        private void GrdSupplierPO_Click(object sender, EventArgs e)
        {

        }

        private void GrdPOSupplier_SetupEditor(object sender, RowColEventArgs e)
        {
            GrdPOSupplier.Cols[9].Editor = this.textBox1;
            GrdPOSupplier.Cols[11].Editor = this.textBox2;
            GrdPOSupplier.Cols[13].Editor = this.textBox3;
            GrdPOSupplier.Cols[21].Editor = this.textBox4;
            GrdPOSupplier.Cols[18].Editor = this.TxtDis;
        }

        private void TxtPageNo_Enter(object sender, EventArgs e)
        {
            if (GrdSupplierPO.Rows.Count > 1)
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

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox2, e);
        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox3, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox2);
        }

        private void textBox3_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox3);
        }


        private void check()
        {
            for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdPOSupplier[i + 1, 10]) == "")
                {
                    GrdPOSupplier[i + 1, 10] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 12]) == "")
                {
                    GrdPOSupplier[i + 1, 12] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 14]) == "")
                {
                    GrdPOSupplier[i + 1, 14] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 19]) == "")
                {
                    GrdPOSupplier[i + 1, 19] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 20]) == "")
                {
                    GrdPOSupplier[i + 1, 20] = "0.00";
                }

                if (Convert.ToString(GrdPOSupplier[i + 1, 23]) == "")
                {
                    GrdPOSupplier[i + 1, 23] = "0.00";
                }

                if (Convert.ToString(GrdPOSupplier[i + 1, 24]) == "")
                {
                    GrdPOSupplier[i + 1, 24] = "0.00";
                }

                if (Convert.ToString(GrdPOSupplier[i + 1, 25]) == "")
                {
                    GrdPOSupplier[i + 1, 25] = "0.00";
                }

                if (Convert.ToString(GrdPOSupplier[i + 1, 26]) == "")
                {
                    GrdPOSupplier[i + 1, 26] = "0.00";
                }

                if (Convert.ToString(GrdPOSupplier[i + 1, 27]) == "")
                {
                    GrdPOSupplier[i + 1, 27] = "0.00";
                }

                if (Convert.ToString(GrdPOSupplier[i + 1, 28]) == "")
                {
                    GrdPOSupplier[i + 1, 28] = "0.00";
                }

                if (Convert.ToString(GrdPOSupplier[i + 1, 29]) == "")
                {
                    GrdPOSupplier[i + 1, 29] = "0.00";
                }

                if (Convert.ToString(GrdPOSupplier[i + 1, 30]) == "")
                {
                    GrdPOSupplier[i + 1, 30] = "0.00";
                }

                if (Convert.ToString(GrdPOSupplier[i + 1, 31]) == "")
                {
                    GrdPOSupplier[i + 1, 31] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 22]) == "")
                {
                    GrdPOSupplier[i + 1, 22] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 23]) == "")
                {
                    GrdPOSupplier[i + 1, 23] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 24]) == "")
                {
                    GrdPOSupplier[i + 1, 24] = "0.00";
                }
                if (Convert.ToString(GrdPOSupplier[i + 1, 25]) == "")
                {
                    GrdPOSupplier[i + 1, 25] = "0.00";
                }
            }

        }

        private void ChkPreClose_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkPreClose.Checked == true)
            {
                string ISPOAmd = "";
                ISPOAmd = SW.SWGet_Name("PoNo", "Tbl_POSupplierAmdHd", "PoNo", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text);
                if (Convert.ToString(ISPOAmd) == "")
                {
                    lblRem.Visible = true;
                    TxtRem.Visible = true;
                    DataTable DeleteDtData = new DataTable();
                    DeleteDtData = BL.POSupplierSelect("PRECLOSEPO", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, "", "", "", "", "", MdlAuto.StrUserName, "", "", "",TxtSItemCode.Text);
                    double PNDQtyValueCal = 0.00;
                    if (DeleteDtData.Rows.Count > 0)
                    {
                        object PNDQtyValue = DeleteDtData.Compute("Sum(PendingQty)", "");
                        if (Convert.ToString(PNDQtyValue) != "")
                        {
                            PNDQtyValueCal = Convert.ToDouble(PNDQtyValue);
                        }
                        else
                        {
                            PNDQtyValueCal = 0.00;
                        }
                    }

                    if (PNDQtyValueCal > 0)
                    {
                        PopUp pop = new PopUp();
                        pop.Data(DeleteDtData, this, "Supplier PO", null);
                        pop.ShowDialog();
                    }
                    else
                    {
                        //MessageBox.Show("Available Pending Qty is : 0", SW.strCompanyName);
                        ChkPreClose.Checked = true;
                    }
                }
                else
                {
                    MessageBox.Show("This purchase order moved to Purchase order amendment", SW.strCompanyName);
                    ChkPreClose.Checked = false;
                }
            }
            else
            {
                lblRem.Visible = false;
                TxtRem.Visible = false;
            }
        }

        private void TxtDis_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(TxtDis, e);
        }

        private void TxtDis_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtDis);
        }

        private void GrbSubmit_Enter(object sender, EventArgs e)
        {

        }

        private void TxtDepartName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Department");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);
        }

        private void TxtDepartName_Enter(object sender, EventArgs e)
        {
            label24.Visible = true;
        }

        private void TxtDepartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtDepartName_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtDepartName_Leave(object sender, EventArgs e)
        {
            label24.Visible = false;
        }

        private void TxtRequestBy_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("RequestBy");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);
        }

        private void TxtRequestBy_Enter(object sender, EventArgs e)
        {
            label25.Visible = true;
        }

        private void TxtRequestBy_KeyDown(object sender, KeyEventArgs e)
        {


            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("RequestBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtRequestBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("RequestBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtRequestBy_Leave(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (txtSLocationCode.Text != "")
            {

            }
        }

        private void GrdSupplierPO_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdSupplierPO);
            GrdSupplierPO.Select(1, 1);
        }

        private void button1_Click(object sender, EventArgs e)
        {

            InnerPanel.Visible = true;
            GrpItemSelect.Visible = true;
            InnerPanel.BringToFront();
            GrpItemSelect.BringToFront();
            GrpCurrency.Visible = false;

            c1FlexGridItem.Rows.Count = 1;
            c1FlexGridItem.Rows.Count = 2;

            c1FlexGridItem.Visible = true;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable dt = new DataTable();
            if (CmbType.Text == "Against Internal Order")
            {
                dt = BL.POSupplierSelect("InternalWoOrder", "", "", txtSuppCode.Text, "", "", "", "", "", "", "", TxtInternalWoNo.Text);
            }
            else
            {
                dt = BL.POSupplierSelect("ItemType", "", "", txtSuppCode.Text, "", "", "", "", "", "", CmbPOType.Text, TxtSItemCode.Text);
            }
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        c1FlexGridItem.Rows.Add();
                        c1FlexGridItem[i + 1, 1] = dt.Rows[i]["Item Code"].ToString();
                        c1FlexGridItem[i + 1, 2] = dt.Rows[i]["Item Name"].ToString();
                        if (Convert.ToString(dt.Rows[i]["CustomerPartNo"]) == "" || Convert.ToString(dt.Rows[i]["CustomerPartNo"]) == null)
                        {
                            c1FlexGridItem[i + 1, 3] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["Item Code"].ToString());
                        }
                        else
                        {
                            c1FlexGridItem[i + 1, 3] = dt.Rows[i]["CustomerPartNo"].ToString();
                        }
                        c1FlexGridItem[i + 1, 4] = dt.Rows[i]["Uom"].ToString();
                        c1FlexGridItem[i + 1, 5] = dt.Rows[i]["Rate"].ToString();
                        c1FlexGridItem[i + 1, 7] = dt.Rows[i]["percentage"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(c1FlexGridItem);
            
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            if (CmbPOType.Text == "IMPORT")
            {
                GrpCurrency.Visible = true;
            }
            else
            {
                GrpCurrency.Visible = false;
            }
            GrdPOSupplier.Rows.Count = 1;
            //GrdPOSupplier.Rows.Count = 2;
            DataTable dt = new DataTable();
            DataTable DtItem = new DataTable();
            DataRow DRow = null;
            dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
            dt.Columns.Add(new DataColumn("Uom", typeof(string)));
            dt.Columns.Add(new DataColumn("Rate", typeof(string)));

            for (int i = 1; i < c1FlexGridItem.Rows.Count; i++)
            {
                if (Convert.ToBoolean(c1FlexGridItem[i,5]) == true)
                {
                    DRow = dt.NewRow();
                    DRow["ItemCode"] = Convert.ToString(c1FlexGridItem[i, 1]);
                    DRow["ItemName"] = Convert.ToString(c1FlexGridItem[i, 2]);
                    DRow["Uom"] = Convert.ToString(c1FlexGridItem[i, 3]);
                    DRow["Rate"] = Convert.ToString(c1FlexGridItem[i, 4]);
                    dt.Rows.Add(DRow);
                    DtItem = dt;
                }
            }

            if (DtItem.Rows.Count > 0)
            {
                for (int i = 0; i < DtItem.Rows.Count; i++)
                {
                    GrdPOSupplier.Rows.Add();
                    GrdPOSupplier[i + 1, 3] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 4] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 11] = DtItem.Rows[i]["Uom"].ToString();
                    GrdPOSupplier[i + 1, 12] = DtItem.Rows[i]["Rate"].ToString();
                    GrdPOSupplier[i + 1, 6] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 7] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 38] = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
            GrpItemSelect.Visible = false;
            SW.SWRowHeaderNocomp(GrdPOSupplier);

            if (CmbType.Text == "Against Internal Order")
            {
                DataTable dtVendor = new DataTable();
                dtVendor = BL.POSupplierSelect("InternalWoOrderVendorDetails", "", "", txtSuppCode.Text, "", "", "", "", "", "", "", TxtInternalWoNo.Text);
                if (dtVendor.Rows.Count > 0)
                {
                    txtSuppCode.Text = dtVendor.Rows[0]["Vendorcode"].ToString();
                    TxtSuppName.Text = dtVendor.Rows[0]["VendorName"].ToString();
                }
            }
        }
        private void LoadReport(string status)
        {

            string ToEmail = "Balaji.g@swottech.in";
            string FromEmail = "Sivalingam.m@swottech.in";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.rediffmailpro.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Item are" +" "+ status + "" + Environment.NewLine;
            string PONo = Environment.NewLine + "PONO :" + " " + TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text + "" + Environment.NewLine;
            string SupplierName = Environment.NewLine + "Supplier Name :" + " " + TxtSuppName.Text + "" + Environment.NewLine;

            string Msg1 = Environment.NewLine + Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Purchase Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "PURCHASE ORDER APPROVAL ";
            mail.Body = Msg + PONo + SupplierName + Msg1 + Environment.NewLine + Msg3;
            if (PreparedByEmail != "")
            {
                mail.CC.Add(PreparedByEmail);
            }
            if(ApprovedByEmail != "")
            {
                mail.CC.Add(ApprovedByEmail);
            }
            if(RequstedByEmail != "")
            {
                mail.CC.Add(RequstedByEmail);
            }
            mail.CC.Add("Sivalingam.m@swottech.in");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("Sivalingam.m@swottech.in", "lingamsiva");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        }

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Item");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_Enter(object sender, EventArgs e)
        {

            if (TxtSItemCode.Text == "Press F1 For Choose")
            {
                TxtSItemCode.Text = "";
                TxtSItemCode.ForeColor = Color.Gray;
            }
        }

        private void TxtSItemCode_Leave(object sender, EventArgs e)
        {
            if (TxtSItemCode.Text.Length == 0)
            {
                TxtSItemCode.Text = "Press F1 For Choose";
                TxtSItemCode.ForeColor = Color.Gray;
            }
        }

        private void TxtSItemCode_Layout(object sender, LayoutEventArgs e)
        {

        }

        private void GrdSupplierPO_AfterSort_1(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdSupplierPO);
            GrdSupplierPO.Select(1, 1);
        }
        public void DisplayExcelTableCom(string EnquiryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                FlexCommonAttach.Rows.Count = 1;
                DtDataCom = BL.POSupplierSelect("SelectExcelCom", po, "", "", "", "", "", "", "", "", "", TxtSItemCode.Text);
               // DtDataCom = BL.SelectCustEnq("SelectExcelCom", EnquiryNo, "", "", "", "", "", "");
                //int row = dt.Rows.Count;
                //if (row > 0)
                //{
                //    for (int i = 0; i < row; i++)
                //    {
                //        FlexDwgExcel.Rows.Add();
                //        FlexDwgExcel[i + 1, 1] = dt.Rows[i]["DrawingNo"].ToString();

                //    }

                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdSupplierPO_MouseClick_1(object sender, MouseEventArgs e)
        {
            int CurrentRow = GrdSupplierPO.Row;

            if (GrdSupplierPO.MouseRow > 0)
            {
                if (CurrentRow >= 1)
                {
                    if (Convert.ToString(GrdSupplierPO[CurrentRow, 1]) != "")
                    {
                        if (GrdSupplierPO.ColSel == 9)                         
                        {
                            SW.SetFunctionalrights("Purchase", "Purchase Order GST");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";                        
                            TxtLocationCode.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 6]);
                            TxtLocationName.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 7]);
                            string sp = (Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                           // txtPoNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                            txtPoNo.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 1]).Substring(sps[0].Length - 9, 9);
                            TxtAccYr.Text = sps[1];
                            txtSuppCode.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 3]);
                            TxtSuppName.Text = Convert.ToString(GrdSupplierPO[CurrentRow, 4]);
                            DisplayHeaderTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            string s = TxtPackFwdAmt.Text;
                            string s1 = TxtOtherCharges.Text;
                            DisplaypoTermsCondition(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            DisplayDtTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            DisplayScheduleTable(Convert.ToString(GrdSupplierPO[CurrentRow, 1]));
                            DisplayExcelTableCom(Convert.ToString(GrdSupplierPO[CurrentRow, 1])); 
                            ChkPreClose.Visible = true;
                            TbCtrlSuppPo.SelectedTab = Add;
                            TxtLocationCode.Focus();
                            TxtPackFwdAmt.Text = s;
                            TxtOtherCharges.Text = s1;                           
                            //ChkWithSchedule.Enabled = true;
                            SW.SWFormButtonStatus(this, "Update");
                            GrdSupplierPO.Col = 1;
                        }
                        else if (GrdSupplierPO.ColSel == 10)
                        {
                            SW.SetFunctionalrights("Purchase", "Purchase Order GST");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if ((SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierHd", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "Status", "Approved", "Purchase Order Approval")) == false)
                            {
                                return;
                            }
                            if (SW.ChkReverseData("This Purchase Order No", "Tbl_GrnSchedule", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "Supplier GRN"))
                            {
                                if (SW.ChkReverseData("This Purchase Order No", "Tbl_POSupplierAmdHd", "PoNo", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "Purchase Order Amendment"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        FrmPOSupplier_Activated("", e);
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.POSupplierSelect("Delete", Convert.ToString(GrdSupplierPO[CurrentRow, 1]), "", "", "", "", "", MdlAuto.StrUserName, "", "", "","");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        GrdSupplierPO.Col = 1;

                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            ClearData();
                                            TxtSPoNo.Clear();
                                            if (GrdSupplierPO.Rows.Count > 1)
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = false;
                                            }
                                            else
                                            {
                                                TxtPageNo.Text = "1";
                                                TxtPageNo.ReadOnly = true;

                                            }
                                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                            TxtPageNo.Text = "1";
                                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                            FillGrid("");
                                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);

                                        }
                                        else
                                        {
                                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                        }
                                    }
                                    GrdSupplierPO.Col = 1;
                                }
                            }
                        }
                        //else if (GrdPOSupplier.ColSel == 1)
                        //{
                        //    SW.SWRowHeaderNocomp(GrdSupplierPO);
                        //}
                    }
                }
            }
        }

        private void BtnOk_Click_1(object sender, EventArgs e)
        {
            InnerPanel.Visible = false;
            GrpItemSelect.Visible = false;
            if (CmbPOType.Text == "IMPORT")
            {
                GrpCurrency.Visible = true;
            }
            else
            {
                GrpCurrency.Visible = false;
            }
            GrdPOSupplier.Rows.Count = 1;
            //GrdPOSupplier.Rows.Count = 2;
            DataTable dt = new DataTable();
            DataTable DtItem = new DataTable();
            DataRow DRow = null;
            dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
            dt.Columns.Add(new DataColumn("Uom", typeof(string)));
            dt.Columns.Add(new DataColumn("Rate", typeof(string)));

            for (int i = 1; i < c1FlexGridItem.Rows.Count; i++)
            {
                if (Convert.ToBoolean(c1FlexGridItem[i, 5]) == true)
                {
                    DRow = dt.NewRow();
                    DRow["ItemCode"] = Convert.ToString(c1FlexGridItem[i, 1]);
                    DRow["ItemName"] = Convert.ToString(c1FlexGridItem[i, 2]);
                    DRow["Uom"] = Convert.ToString(c1FlexGridItem[i, 3]);
                    DRow["Rate"] = Convert.ToString(c1FlexGridItem[i, 4]);
                    dt.Rows.Add(DRow);
                    DtItem = dt;
                }
            }

            if (DtItem.Rows.Count > 0)
            {
                for (int i = 0; i < DtItem.Rows.Count; i++)
                {
                    GrdPOSupplier.Rows.Add();
                    GrdPOSupplier[i + 1, 3] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 4] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 11] = DtItem.Rows[i]["Uom"].ToString();
                    GrdPOSupplier[i + 1, 12] = DtItem.Rows[i]["Rate"].ToString();
                    GrdPOSupplier[i + 1, 6] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 7] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 38] = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }

            SW.SWRowHeaderNocomp(GrdPOSupplier);

            if (CmbType.Text == "Against Internal Order")
            {
                DataTable dtVendor = new DataTable();
                dtVendor = BL.POSupplierSelect("InternalWoOrderVendorDetails", "", "", txtSuppCode.Text, "", "", "", "", "", "", "", TxtInternalWoNo.Text);
                if (dtVendor.Rows.Count > 0)
                {
                    txtSuppCode.Text = dtVendor.Rows[0]["Vendorcode"].ToString();
                    TxtSuppName.Text = dtVendor.Rows[0]["VendorName"].ToString();
                }
            }
        }

        private void textBox5_Enter(object sender, EventArgs e)
        {

            //SW.VisibleF1Hlp(DTP3, lblDate1, 0);
            //lblDate1.Visible = true;
        }

        private void textBox5_KeyPress(object sender, KeyPressEventArgs e)
        {
            //int keyascii = 0;
            //keyascii = Convert.ToInt32(e.KeyChar);
            //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //{
            //    if (SW.SWDateChar(keyascii) != 0)
            //    {
            //        e.Handled = true;
            //        SW.SWDate(keyascii, TxtOurRefDt);
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //    }
            //}
            //else
            //{
            //    e.Handled = false;
            //}
        }

        private void textBox5_Leave(object sender, EventArgs e)
        {

        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtEffectiveDt.Text = Convert.ToDateTime(DTP10.Text).ToString("dd/MM/yyyy");
        }

        private void BtnOk_Click_2(object sender, EventArgs e)
        {
            InnerPanel.Visible = false;
            GrpItemSelect.Visible = false;
            if (CmbPOType.Text == "IMPORT")
            {
                GrpCurrency.Visible = true;
            }
            else
            {
                GrpCurrency.Visible = false;
            }
            GrdPOSupplier.Rows.Count = 1;
            //GrdPOSupplier.Rows.Count = 2;
            DataTable dt = new DataTable();
            DataTable DtItem = new DataTable();
            DataRow DRow = null;
            dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
            dt.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            dt.Columns.Add(new DataColumn("Uom", typeof(string)));
            dt.Columns.Add(new DataColumn("Rate", typeof(string)));
            dt.Columns.Add(new DataColumn("percentage", typeof(string)));
            for (int i = 1; i < c1FlexGridItem.Rows.Count; i++)
            {
                if (Convert.ToBoolean(c1FlexGridItem[i, 6]) == true)
                {
                    if (Convert.ToString(c1FlexGridItem[i, 1]) != "")
                    {
                        DRow = dt.NewRow();
                        DRow["ItemCode"] = Convert.ToString(c1FlexGridItem[i, 1]);
                        DRow["ItemName"] = Convert.ToString(c1FlexGridItem[i, 2]);
                        DRow["CustomerPartNo"] = Convert.ToString(c1FlexGridItem[i, 3]);
                        DRow["Uom"] = Convert.ToString(c1FlexGridItem[i, 4]);
                        DRow["Rate"] = Convert.ToString(c1FlexGridItem[i, 5]);
                        DRow["percentage"] = Convert.ToString(c1FlexGridItem[i, 7]);
                        dt.Rows.Add(DRow);
                        DtItem = dt;
                    }
                }
            }

            if (DtItem.Rows.Count > 0)
            {
                for (int i = 0; i < DtItem.Rows.Count; i++)
                {
                    GrdPOSupplier.Rows.Add();
                    GrdPOSupplier[i + 1, 3] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 4] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 5] = DtItem.Rows[i]["CustomerPartNo"].ToString();
                    GrdPOSupplier[i + 1, 11] = DtItem.Rows[i]["Uom"].ToString();
                    GrdPOSupplier[i + 1, 12] = DtItem.Rows[i]["Rate"].ToString();
                    GrdPOSupplier[i + 1, 6] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 7] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 38] = SW.SWDateNow().ToString("dd/MM/yyyy");
                    GrdPOSupplier[i + 1, 26] = DtItem.Rows[i]["percentage"].ToString();
                }
            }

            //New
            if (ChkOpenPo.Checked == true)
            {
               
                for (int i = 0; i < GrdPOSupplier.Rows.Count - 1; i++)
                {
                    GrdPOSupplier[i + 1, 10] = "1.00";
                    textBox1.ReadOnly = true;
                }
                SubTotal();
                GrdPOSupplier.Cols[10].AllowEditing = false;

            }

            SW.SWRowHeaderNocomp(GrdPOSupplier);

            if (CmbType.Text == "Against Internal Order")
            {
                DataTable dtVendor = new DataTable();
                dtVendor = BL.POSupplierSelect("InternalWoOrderVendorDetails", "", "", txtSuppCode.Text, "", "", "", "", "", "", "", TxtInternalWoNo.Text);
                if (dtVendor.Rows.Count > 0)
                {
                    txtSuppCode.Text = dtVendor.Rows[0]["Vendorcode"].ToString();
                    TxtSuppName.Text = dtVendor.Rows[0]["VendorName"].ToString();
                }
            }
        }
      

        private void GrpHd_Enter(object sender, EventArgs e)
        {

        }

        private void DTP11_ValueChanged(object sender, EventArgs e)
        {
            TxtValidupto.Text = Convert.ToDateTime(DTP11.Text).ToString("dd/MM/yyyy");
            if (TxtPoDate.Text != "")
            {
                //if (TxtValidupto.Text < TxtPoDate.Text)
                //{
                //    MessageBox.Show("ValidDate Should Not Be Lesser than PO Date");
                //}
            }
            
        }

        private void TxtPackFwdAmt_TextChanged(object sender, EventArgs e)
        {
            //CalculateNetTotal();
        }

        private void GrpCurrency_Enter(object sender, EventArgs e)
        {

        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Against Internal Order")
            {
                lblInWono.Visible = true;
                TxtInternalWoNo.Visible = true;
                lblman.Visible = true;
                GrdPOSupplier.Cols[11].AllowEditing = true;
            }
            else
            {
                TxtInternalWoNo.Clear();
                lblInWono.Visible = true;
                TxtInternalWoNo.Visible = true;
                lblman.Visible = false;
                GrdPOSupplier.Cols[11].AllowEditing = false;
            }
        }

        private void TxtInternalWoNo_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                //if (txtSuppCode.Text != "")
                //{
                if (CmbType.Text == "Against Internal Order")
                {
                    Callsearch("InternalWono");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                }
                //}
                //else
                //{
                //    MessageBox.Show("Supplier code Should not empty");
                //    return;
                //}
            }
        }

        private void TxtInternalWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //if (txtSuppCode.Text != "")
                //{
                if (CmbType.Text == "Against Internal Order")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InternalWono");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Supplier code Should not empty");
                    //    return;
                    //}
                }
            }

        }

        private void TxtInternalWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (CmbType.Text == "Against Internal Order")
                {
                    //if (txtSuppCode.Text != "")
                    //{
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("InternalWono");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Supplier code Should not empty");
                    //    return;
                    //}
                }
            }
        }

        private void FlxGrdCustItemMap_DoubleClick(object sender, EventArgs e)
        {
            if (FlxGrdCustItemMap.ColSel == 1)
            {
                int selectedRow = FlxGrdCustItemMap.Row;
                    Callsearch("Terms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                
            }
        }

        private void FlxGrdCustItemMap_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
           
                if ((int)e.KeyCode == keyCode)
                {
                    if (FlxGrdCustItemMap.ColSel == 1)
                    {
                        Callsearch("Terms");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                        FrmV.ShowDialog(this);
                    }
                    //if (FlexGrdCustEnquiry.ColSel == 26)
                    //{
                    //    int selectedRow = FlexGrdCustEnquiry.RowSel;
                    //    if (FlexGrdCustEnquiry[selectedRow, 1] != "")
                    //    {
                    //        FlexGrdCustEnquiry.Cols[26].AllowEditing = false;
                    //        Callsearch("CustRevNo");
                    //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "WO");
                    //        FrmV.ShowDialog(this);
                    //    }
                    //}
                }
         
         
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdCustItemMap.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdCustItemMap);
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlxGrdCustItemMap.RowSel;
                int Col = FlxGrdCustItemMap.ColSel;

                FlxGrdCustItemMap.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdCustItemMap);
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdCustItemMap, FlxGrdCustItemMap.Cols.Count, 13);
            }
        }
        private void FillInnerGrid(DataTable DataTab, String st)
        {
            int selectedRow = FlxGrdCustItemMap.Row;
            //if (!string.IsNullOrEmpty(Convert.ToString(GrdflxSCPO[selectedRow, 1])))
            //{
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData7")
            {
                FlxGrdCustItemMap.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData7.Rows[inti]["PONo"].ToString() == (TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text)))
                    {
                        FlxGrdCustItemMap.Rows.Add();
                        FlxGrdCustItemMap[inti + 1, 1] = DataTab.Rows[inti]["TermsCondition"].ToString();
                        FlxGrdCustItemMap[inti + 1, 2] = DataTab.Rows[inti]["TermsId"].ToString();
                        TxtTermstype.Text = DataTab.Rows[inti]["TermsType"].ToString();
                        intr += 1;
                    }
                }
            }
        }
        private void BtnTerms_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGrid(DtData7, "DtData7");
                    PnlTermsCondition.Visible = true;
                    FlxGrdCustItemMap.Visible = true;
                    PnlTermsCondition.BringToFront();
                    FlxGrdCustItemMap.BringToFront();
                    TxtPDcNo1.Text = txtPoNo.Text;
                    TxtPDcDate1.Text = TxtPoDate.Text;

                }
                else
                {

                    PnlTermsCondition.Visible = true;
                    FlxGrdCustItemMap.Visible = true;
                    PnlTermsCondition.BringToFront();
                    FlxGrdCustItemMap.BringToFront();
                    //GrpCurrency.Visible = false;

                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    TxtPDcNo1.Text = txtPoNo.Text;
                    TxtPDcDate1.Text = TxtPoDate.Text;
                }
            }
            else
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGrid(DtData7, "DtData7");
                    PnlTermsCondition.Visible = true;
                    FlxGrdCustItemMap.Visible = true;
                    PnlTermsCondition.BringToFront();
                    FlxGrdCustItemMap.BringToFront();
                    TxtPDcNo1.Text = txtPoNo.Text;
                    TxtPDcDate1.Text = TxtPoDate.Text;

                }
                else
                {
                    PnlTermsCondition.Visible = true;
                    FlxGrdCustItemMap.Visible = true;
                    PnlTermsCondition.BringToFront();
                    FlxGrdCustItemMap.BringToFront();
                    //GrpCurrency.Visible = false;

                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    TxtPDcNo1.Text = txtPoNo.Text;
                    TxtPDcDate1.Text = TxtPoDate.Text;
                    // DataTable dt = new DataTable();
                    int CurrentRow = GrdSupplierPO.Row;
                    //GrdPOSupplier.Rows.Count = 1;
                    po = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;


                    DataTable dt = BL.POSupplierSelect("sELECTerms", po, "", "", "", "", "", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlxGrdCustItemMap.Rows.Add();
                            FlxGrdCustItemMap[i + 1, 1] = dt.Rows[i]["TermsCondition"].ToString();
                            FlxGrdCustItemMap[i + 1, 2] = dt.Rows[i]["TermsId"].ToString();
                        }

                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }

                }
            }
        }
      

        private void BtnpacDet_Click(object sender, EventArgs e)
        {
        //    if (TxtTermstype.Text != "")
        //    {
                int CurrentRow = FlxGrdCustItemMap.RowSel;
                DataTable DtData6 = new DataTable();

                DtData6.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("PoDate", typeof(string)));
                DtData6.Columns.Add(new DataColumn("TermsCondition", typeof(string)));
                DtData6.Columns.Add(new DataColumn("TermsId", typeof(string)));
                DtData6.Columns.Add(new DataColumn("TermsType", typeof(string)));
                DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));
                //DtData6.Clear();
                for (int j = 1; j < FlxGrdCustItemMap.Rows.Count; j++)
                {
                    DRow8 = DtData6.NewRow();
                    DRow8["PoNo"] = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                    DRow8["PoDate"] = TxtPoDate.Text;
                    DRow8["TermsCondition"] = Convert.ToString(FlxGrdCustItemMap[j, 1]);
                    DRow8["TermsId"] = Convert.ToDouble(FlxGrdCustItemMap[j, 2]);
                    DRow8["SINO"] = Convert.ToInt32(j);
                    DRow8["TermsType"] = TxtTermstype.Text;
                    DtData6.Rows.Add(DRow8);
                    DtAllocate6 = DtData6;
                }

                DtData7 = DtData6.Copy();
                PnlTermsCondition.Visible = false;
            //}
            //else
            //{
            //    MessageBox.Show("Terms Type Should Not be Empty");
            //    TxtTermstype.Focus();
            //}
        }

        private void BtnPacCancel_Click(object sender, EventArgs e)
        {
            PnlTermsCondition.Visible = false;
            FlxGrdCustItemMap.Rows.Count = 1;
            //TxtPDcNo1.Text = "";
            //TxtPDcDate1.

        }


        public void AutoComplete()
        {
            //dt = BL.POSupplierSelect("PayNow", "", "", "", "", "", "", "", "", "", "", TxtPaymentTerms.Text);
            //SW.SWSetAutoCompleteTextBox(TxtPaymentTerms, dt);
        }

        private void TxtPaymentTerms_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("PaymentTerms");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtPaymentTerms_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PaymentTerms");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);
        }

        private void TxtTermstype_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TermsNew");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);
        }

        private void TxtTermstype_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("TermsNew");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {

        }
        private void LoadReport()
        {
            try
            {
                String com = SupInspNo;
                string Title3 = "", SS = "", ServerPort = "", UserName = "", Password = "";
                string FromEmail = "", ToMail = "";
                ConnectionInfo connectionInfo = new ConnectionInfo();
                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                if (Convert.ToString(MdlAuto.StrAccYearNew) == "" || Convert.ToString(MdlAuto.StrAccYearNew) == "2019-2020" || Convert.ToString(MdlAuto.StrAccYearNew) == "2018-2019")
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                else
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                connectionInfo.UserID = SW.ini_USERID.Trim();
                connectionInfo.Password = SW.ini_PASSWORD.Trim();
                
                MailMessage mail = new MailMessage();

                #region AddMailDetails
                DataTable Dtmail = new DataTable();
                DataTable Dt = new DataTable();
                DataTable dt = new DataTable();
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                dt = BL.POSupplierMail("GetEmailID", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, EmployeeCode);
                if (dt.Rows.Count > 0)
                {
                    FromEmail = dt.Rows[0]["Email1"].ToString();
                }
                else
                {
                    MessageBox.Show("Please Update the UserMail information");
                    return;
                }
                Dt = BL.MailProcesshd("GetEmailID", Dtmail, "", "", "Purchase Order GST", "", "", "", "");
                if (Dt.Rows.Count > 0)
                {
                    //SmtpClient SmtpServer = new SmtpClient(Dt.Rows[0]["SmtpServer"].ToString());
                    SmtpClient SmtpServer = new SmtpClient("smtp.gmail.com");
                    SmtpClient client = new SmtpClient();
                    DataTable DtPartyMail = new DataTable();
                    //FromEmail = Dt.Rows[0]["FromMail"].ToString();
                    ToMail = Dt.Rows[0]["ToMail"].ToString();
                    string CC = Dt.Rows[0]["CC"].ToString();
                    string BCC = Dt.Rows[0]["BCC"].ToString();
                    ServerPort = Dt.Rows[0]["SmtpServer"].ToString();
                    UserName = Dt.Rows[0]["UserName"].ToString();
                    Password = Dt.Rows[0]["Password"].ToString();
                    string PONo = Environment.NewLine + "PONO :" + " " + TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text + "" + Environment.NewLine;
                    string SupplierName = Environment.NewLine + "Supplier Name :" + " " + TxtSuppName.Text + "" + Environment.NewLine;
                    string Msg1 = Environment.NewLine + Approveditem;
                    string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Purchase Team" + Environment.NewLine + "Metal Forms Pvt Ltd.";
                    mail = new MailMessage(FromEmail, ToMail);
                    mail.IsBodyHtml = true;
                    mail.Subject = "PURCHASE ORDER";

                    DataTable Data4 = new DataTable();
                    Data4 = BL.POSupplierMail("Fill", TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text, EmployeeCode);
                    if (Data4.Rows.Count > 0)
                    {
                        Title3 = "PURCHASE ORDER ";
                        SS = ConvertDataTableToHTMLNEW(Data4, Title3);
                    }

                    mail.Body = Environment.NewLine + "<!DOCTYPE html><html><head></head><body>" + "<br/>" + "<center><h2 color='MediumTurquoise';align='Center';><u>" + Title3 + "</u></h2></center>" + "<br/>" + SS
                           + "<br/>" + "</body></html>";
                    if (PreparedByEmail != "")
                    {
                        mail.CC.Add(PreparedByEmail);
                    }
                    if (ApprovedByEmail != "")
                    {
                        mail.CC.Add(ApprovedByEmail);
                    }
                    if (RequstedByEmail != "")
                    {
                        mail.CC.Add(RequstedByEmail);
                    }
                    //mail.CC.Add(CC);
                    //var client = new SmtpClient("smtp.gmail.com", 587);
                    SmtpServer.Port = 587;
                    
                    SmtpServer.EnableSsl = true;
                    client.UseDefaultCredentials = true;
                    SmtpServer.Credentials = new System.Net.NetworkCredential(UserName, Password);
                    SmtpServer.Send(mail);
                    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                }
                else
                {
                    MessageBox.Show("Please Update the Mail information", SW.strCompanyName);
                    return;
                }

                #endregion
            }
            catch (Exception ex)
            {
                MessageBox.Show("E-Mail not Send. " + ex.Message);
            }

        }
        public static string ConvertDataTableToHTMLNEW(DataTable dt, string Title = "")
        {
            string html = "<table style='border-collapse: collapse;'>";
            int i;
            //
            html += "<tr>";
            html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;text-align:center;' colspan='" + dt.Columns.Count + "'>" + Title + "</th>";
            html += "</tr>";
            //add header row
            html += "<tr>";
            for (i = 0; i < dt.Columns.Count; i++)
                html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;'>" + dt.Columns[i].ColumnName + "</th>";
            html += "</tr>";
            //add rows

            for (i = 0; i < dt.Rows.Count - 1; i++)
            {
                if ((i + 1) % 2 == 0)
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #ffffe6; '>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
                else
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
            }

            html += "<tr>";
            for (int j = 0; j < dt.Columns.Count; j++)
                html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px;background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
            html += "</tr>";

            html += "</table>";
            return html;
        }
        public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommonNew SW = new SWOTCommonNew();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = true;
                
            }
            else
            {
                _retChk = false;
            }
            vmCon.Close();
            return _retChk;
        }

        private void btnatch_Click(object sender, EventArgs e)
        {
            PanelCommonAttch.Visible = true;
            PanelCommonAttch.BringToFront();
            FlexCommonAttach.BringToFront();
            FlexCommonAttach.Rows.Count = 1;
            TxtinnCust.Text = txtSuppCode.Text;
            TxtInneCustName.Text = TxtSuppName.Text;
            ////if(bt
            //if (FlexCommonAttach.Rows.Count == 1)
            //{
            //    FlexCommonAttach.Rows.Count = 1;
            //    FlexCommonAttach.Rows.Count = 2;
            //}
            if (DtDataCom.Rows.Count >= 1)
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    FillInnerGridCom1(DtDataCom, "DtDataCom");
                }
                else
                {
                    FillInnerGridCom(DtDataCom, "DtDataCom");
                }
                if (FlexCommonAttach.Rows.Count == 1)
                {

                    FlexCommonAttach.Rows.Count = 1;
                    FlexCommonAttach.Rows.Count = 2;
                }
            }
            else
            {
                if (FlexCommonAttach.Rows.Count == 1)
                {
                    FlexCommonAttach.Rows.Count = 1;
                    FlexCommonAttach.Rows.Count = 2;
                }
            }

        }
        private void FillInnerGridCom1(DataTable DataTab, String st)
        {

            String str = null;
            str = DataTab.ToString();
            if (st == "DtDataCom")
            {
                FlexCommonAttach.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    //if ((DataTab.Rows[inti]["EnquiryNo"].ToString() == TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text))
                    //{
                    FlexCommonAttach.Rows.Count += 1;
                    FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 1] = DataTab.Rows[inti]["DocNo"].ToString();
                    FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 4] = DataTab.Rows[inti]["FielPath"].ToString();
                    fill = true;
                    intr += 1;
                    //}

                }
            }

        }
        private void FillInnerGridCom(DataTable DataTab, String st)
        {

            String str = null;
            str = DataTab.ToString();
            if (st == "DtDataCom")
            {
                FlexCommonAttach.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DataTab.Rows[inti]["PoNo"].ToString() == TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text))
                    {
                        FlexCommonAttach.Rows.Count += 1;
                        FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 1] = DataTab.Rows[inti]["DocNo"].ToString();
                        FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 4] = DataTab.Rows[inti]["FielPath"].ToString();
                        fill = true;
                        intr += 1;
                    }

                }
            }

        }

        private void FlexCommonAttach_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexCommonAttach.Row;
            if (FlexCommonAttach.ColSel == 2)
            {

                DialogResult result = openFileDialog1.ShowDialog();
                if (result == DialogResult.OK)
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    FlexCommonAttach[selectedRow, 4] = file;
                    FileExtension = Path.GetExtension(Convert.ToString(FlexCommonAttach[selectedRow, 4]));
                }
            }
            if (FlexCommonAttach.ColSel == 3)
            {
                if (Convert.ToString(FlexCommonAttach[selectedRow, 4]) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            string PAth = Convert.ToString(FlexCommonAttach[selectedRow, 4]);
                            string targetURL = "http:" + PAth;
                            System.Diagnostics.Process.Start(targetURL);
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(FlexCommonAttach[selectedRow, 4]));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(FlexCommonAttach[selectedRow, 4]));
                    }
                }

            }

        }

        private void FlexCommonAttach_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.F2)
            {
                if (FlexCommonAttach.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexCommonAttach);
                    SW.SWRowHeaderNocomp(FlexCommonAttach);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexCommonAttach.RowSel;
                int Col = FlexCommonAttach.ColSel;

                FlexCommonAttach.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexCommonAttach);
                SW.SWRowHeaderNocomp(FlexCommonAttach);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexCommonAttach, FlexCommonAttach.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlexCommonAttach);
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.Salessettingscreen("Selecthd", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;
                            fileName = fileName.Replace("/", "-");

                            string sourcePath = filepath;
                            string targetPath = MdlAuto.IMAGEPATH;
                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;
                            string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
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
                    else
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;
                            fileName = fileName.Replace("/", "-");

                            string sourcePath = filepath;
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry\\" + fileName + "." + sps.Last();
                            string File = Path.GetFileName(ExsitFile);

                            //if (File == fileName + "." + sps.Last())
                            //{
                            //    try
                            //    {
                            //        System.IO.File.Delete(ExsitFile);
                            //    }
                            //    catch (IOException iox)
                            //    {
                            //        Console.WriteLine(iox.Message);
                            //    }
                            //}
                            System.IO.File.Copy(sourceFile, destFile, true);
                        }
                    }
                }
                else
                {
                    if (Convert.ToString(filepath) != "")
                    {
                        //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                        string sp = filepath;
                        string[] sps;
                        sps = sp.Split(".".ToCharArray());
                        string fileName = Item;
                        fileName = fileName.Replace("/", "-");

                        string sourcePath = filepath;
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry\\" + fileName + "." + sps.Last();
                        string File = Path.GetFileName(ExsitFile);

                        //if (File == fileName + "." + sps.Last())
                        //{
                        //    try
                        //    {
                        //        System.IO.File.Delete(ExsitFile);
                        //    }
                        //    catch (IOException iox)
                        //    {
                        //        Console.WriteLine(iox.Message);
                        //    }
                        //}
                        System.IO.File.Copy(sourceFile, destFile, true);
                    }
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void InnerDataDelEcxelCom(DataTable DT2)
        {
            try
            {

                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtDataCom.Rows[j - 1]["PoNo"].ToString() == TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text))
                        {
                            DtDataCom.Rows.Remove(DtDataCom.Rows[j - 1]);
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
        private void BtnCommOk_Click(object sender, EventArgs e)
        {
            for (int i = 1; i < FlexCommonAttach.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexCommonAttach[i, 4]);
                String Drawingno = Convert.ToString(FlexCommonAttach[i, 1]);
                string item = txtSuppCode.Text + "-" + TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text + "-" + Drawingno + "-" + i;
                FileCopy(Path, item);
                FlexCommonAttach[i, 4] = Convert.ToString(UplodeFile);
            }
            InnerDataDelEcxelCom(DtDataCom);
            for (int j = 1; j < FlexCommonAttach.Rows.Count; j++)
            {
                DRowCom = DtDataCom.NewRow();
                DRowCom["PoNo"] = TxtLocationCode.Text + txtPoNo.Text + "/" + TxtAccYr.Text;
                DRowCom["FielPath"] = Convert.ToString(FlexCommonAttach[j, 4]);
                DRowCom["DocNo"] = Convert.ToString(FlexCommonAttach[j, 1]);
                DRowCom["SINO"] = Convert.ToInt32(j);
                DtDataCom.Rows.Add(DRowCom);
                DtAllocateCom = DtDataCom;
            }
            //if (DtDataCom.Rows.Count > 0)
            //{
            //    LblAttachment.Visible = true;
            //    LblAttachment.Text = DtDataCom.Rows.Count + " Attachment Available";
            //    LblAttachment.ForeColor = Color.Green;
            //}
            //else
            //{
            //    LblAttachment.Visible = true;
            //    LblAttachment.Text = "Attachment Not Available";
            //    LblAttachment.ForeColor = Color.Red;
            //}
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PanelCommonAttch.Visible = false;
            PanelCommonAttch.SendToBack();
        }

        private void BtnComm_Click(object sender, EventArgs e)
        {
            PanelCommonAttch.Visible = false;
            PanelCommonAttch.SendToBack();
            FlexCommonAttach.Rows.Count = 1;
        }

        private void TxtEffectiveDt_Leave(object sender, EventArgs e)
        {

        }

        private void TxtEffectiveDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtEffectiveDt);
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

        private void Datetime_ValueChanged(object sender, EventArgs e)
        {

            TxtDueDate.Text = Convert.ToDateTime(Datetime.Text).ToString("dd/MM/yyyy");

        }

        private void TxtDueDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtDueDate);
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

        private void TxtDueDate_Leave(object sender, EventArgs e)
        {
            lblDate1.Visible = false;
            if (TxtDueDate.Text != "")
            {
                if (TxtDueDate.TextLength < 10)
                {
                    SW.IsDate(TxtDueDate.Text);
                    TxtDueDate.Clear();
                    TxtDueDate.Focus();
                }
                //else
                ////{
                //    //if (SW.ValidateLeafYear(TxtSupRefDt) == false)
                //    //{
                //    //    if (SW.EntryDtChk("Our Reference Date", Convert.ToDateTime(TxtPoDate.Text), Convert.ToDateTime(TxtOurRefDt.Text), "Purchase Order Date") == false)
                //    //    {
                //    //        TxtOurRefDt.Text = "";
                //    //        TxtOurRefDt.Focus();
                //    //    }

                //    //}
                //    //else
                //    {
                //        MessageBox.Show("Invalid Date");
                //    }
                // }
            }
        }

        private void c1FlexGridItem_Click(object sender, EventArgs e)
        {

        }

        private void TxtPartScode_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("VendorpoItem");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);
        }

        private void TxtPartScode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("VendorpoItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

            e.Handled = true;
        }

        private void TxtPartScode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("VendorpoItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtPartScode_Leave(object sender, EventArgs e)
        {
            try
            {
                String PartNo, Partno1, OrderNo;
                int count = 0;
                for (int i = 0; i < c1FlexGridItem.Rows.Count - 1; i++)
                {
                    PartNo = Convert.ToString(c1FlexGridItem[i + 1, 1]);
                    if ((PartNo).ToUpper() == (TxtPartScode.Text).ToUpper())
                    {
                        c1FlexGridItem.Select(i + 1, 1);
                        count = count + 1;
                        /* GrdflxSuppPrice.SetCellStyle(i + 1, 1, NewStyle2);
                         NewStyle2.BackColor = System.Drawing.Color.Tomato;*/
                        return;
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartScode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String PartNo, Partno1, OrderNo;
                int count = 0;
                for (int i = 0; i < c1FlexGridItem.Rows.Count - 1; i++)
                {
                    PartNo = Convert.ToString(c1FlexGridItem[i + 1, 1]);
                    if ((PartNo).ToUpper() == (TxtPartScode.Text).ToUpper())
                    {
                        c1FlexGridItem.Select(i + 1, 1);
                        count = count + 1;
                        CellStyle cs = c1FlexGridItem.Styles.Add("First");
                        cs.BackColor = Color.Green;
                        c1FlexGridItem.SetCellStyle(i + 1, 1, cs);
                        c1FlexGridItem.SetCellStyle(i + 1, 2, cs);
                        c1FlexGridItem.SetCellStyle(i + 1, 3, cs);
                        c1FlexGridItem.SetCellStyle(i + 1, 4, cs);
                        c1FlexGridItem.SetCellStyle(i + 1, 5, cs);
                        c1FlexGridItem.SetCellStyle(i + 1, 7, cs);
                        //Convert.ToBoolean(c1FlexGridItem[i,5]) == true
                        c1FlexGridItem[i + 1, 6] = true;
                        //NewStyle2.BackColor = System.Drawing.Color.Tomato;
                        //c1FlexGridItem.SetCellStyle(i + 1, 1, NewStyle2);
                        // NewStyle2.BackColor = System.Drawing.Color.Tomato;
                        return;
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtValidupto_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtValidupto);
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

        private void ChkSelAll_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkSelAll.Checked == true)
                {
                    int i = 0;
                    int grdcount = c1FlexGridItem.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        c1FlexGridItem[i + 1, 6] = true;
                        i++;
                    }
                }
                else
                {
                    int i = 0;
                    int grdcount = c1FlexGridItem.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        c1FlexGridItem[i + 1, 6] = false;
                        i++;
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void button4_Click_1(object sender, EventArgs e)
        {
            groupBox4.Visible = true;
            MRP.Visible = true;
            groupBox4.BringToFront();
            MRP.BringToFront();
            GrpCurrency.Visible = false;

            c1FlexGrid1.Rows.Count = 1;
            c1FlexGrid1.Rows.Count = 2;

            c1FlexGrid1.Visible = true;
            
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable dt = new DataTable();
            if (CmbType.Text == "Against Internal Order")
            {
                dt = BL.POSupplierSelect("InternalWoOrder", "", "", txtSuppCode.Text, "", "", "", "", "", "", "", TxtInternalWoNo.Text);
            }
            else
            {
                dt = BL.POSupplierSelect("ItemType2", "", "", txtSuppCode.Text, "", "", "", "", "", "", CmbPOType.Text, TxtSItemCode.Text);
            }
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    c1FlexGrid1.Rows.Add();
                    c1FlexGrid1[i + 1, 1] = dt.Rows[i]["Item Code"].ToString();
                    c1FlexGrid1[i + 1, 2] = dt.Rows[i]["Item Name"].ToString();
                    if (Convert.ToString(dt.Rows[i]["CustomerPartNo"]) == "" || Convert.ToString(dt.Rows[i]["CustomerPartNo"]) == null)
                    {
                        c1FlexGrid1[i + 1, 3] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["Item Code"].ToString());
                    }
                    else
                    {
                        c1FlexGrid1[i + 1, 3] = dt.Rows[i]["CustomerPartNo"].ToString();
                    }
                    c1FlexGrid1[i + 1, 4] = dt.Rows[i]["Uom"].ToString();
                    c1FlexGrid1[i + 1, 5] = dt.Rows[i]["Rate"].ToString();
                    c1FlexGrid1[i + 1, 7] = dt.Rows[i]["percentage"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(c1FlexGrid1);
            
        }

        private void button5_Click(object sender, EventArgs e)
        {
            groupBox4.Visible = false;
            MRP.Visible = false;
            if (CmbPOType.Text == "IMPORT")
            {
                GrpCurrency.Visible = true;
            }
            else
            {
                GrpCurrency.Visible = false;
            }
            GrdPOSupplier.Rows.Count = 1;
            //GrdPOSupplier.Rows.Count = 2;
            DataTable dt = new DataTable();
            DataTable DtItem = new DataTable();
            DataRow DRow = null;
            dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
            dt.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            dt.Columns.Add(new DataColumn("Uom", typeof(string)));
            dt.Columns.Add(new DataColumn("Rate", typeof(string)));
            dt.Columns.Add(new DataColumn("percentage", typeof(string)));
            for (int i = 1; i < c1FlexGrid1.Rows.Count; i++)
            {
                if (Convert.ToBoolean(c1FlexGrid1[i, 6]) == true)
                {
                    if (Convert.ToString(c1FlexGrid1[i, 1]) != "")
                    {
                        DRow = dt.NewRow();
                        DRow["ItemCode"] = Convert.ToString(c1FlexGrid1[i, 1]);
                        DRow["ItemName"] = Convert.ToString(c1FlexGrid1[i, 2]);
                        DRow["CustomerPartNo"] = Convert.ToString(c1FlexGrid1[i, 3]);
                        DRow["Uom"] = Convert.ToString(c1FlexGrid1[i, 4]);
                        DRow["Rate"] = Convert.ToString(c1FlexGrid1[i, 5]);
                        DRow["percentage"] = Convert.ToString(c1FlexGrid1[i, 7]);
                        dt.Rows.Add(DRow);
                        DtItem = dt;
                    }
                }
            }

            if (DtItem.Rows.Count > 0)
            {
                for (int i = 0; i < DtItem.Rows.Count; i++)
                {
                    GrdPOSupplier.Rows.Add();
                    GrdPOSupplier[i + 1, 3] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 4] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 5] = DtItem.Rows[i]["CustomerPartNo"].ToString();
                    String a = (SW.SWGet_Name("TobePurchase", "Tbl_MRPItems", "ItemCode", DtItem.Rows[i]["ItemCode"].ToString()));
                    GrdPOSupplier[i + 1, 10] = Convert.ToString(a);
                    GrdPOSupplier[i + 1, 11] = DtItem.Rows[i]["Uom"].ToString();
                    GrdPOSupplier[i + 1, 12] = DtItem.Rows[i]["Rate"].ToString();
                    GrdPOSupplier[i + 1, 6] = DtItem.Rows[i]["ItemCode"].ToString();
                    GrdPOSupplier[i + 1, 7] = DtItem.Rows[i]["ItemName"].ToString();
                    GrdPOSupplier[i + 1, 38] = SW.SWDateNow().ToString("dd/MM/yyyy");
                    GrdPOSupplier[i + 1, 26] = DtItem.Rows[i]["percentage"].ToString();
                }
            }

            SW.SWRowHeaderNocomp(GrdPOSupplier);

            if (CmbType.Text == "Against Internal Order")
            {
                DataTable dtVendor = new DataTable();
                dtVendor = BL.POSupplierSelect("InternalWoOrderVendorDetails", "", "", txtSuppCode.Text, "", "", "", "", "", "", "", TxtInternalWoNo.Text);
                if (dtVendor.Rows.Count > 0)
                {
                    txtSuppCode.Text = dtVendor.Rows[0]["Vendorcode"].ToString();
                    TxtSuppName.Text = dtVendor.Rows[0]["VendorName"].ToString();
                }
            }
        }

        private void ChkMRP_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkMRP.Checked == true)
                {
                    int i = 0;
                    int grdcount = c1FlexGrid1.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        c1FlexGrid1[i + 1, 6] = true;
                        i++;
                    }
                }
                else
                {
                    int i = 0;
                    int grdcount = c1FlexGrid1.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        c1FlexGrid1[i + 1, 6] = false;
                        i++;
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMrpItems_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("MRPSItems");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
            FrmV.ShowDialog(this);

        }

        private void TxtMrpItems_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("MRPSItems");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

            e.Handled = true;
        }

        private void TxtMrpItems_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MRPSItems");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtMrpItems_Leave(object sender, EventArgs e)
        {
            try
            {
                String PartNo, Partno1, OrderNo;
                int count = 0;
                for (int i = 0; i < c1FlexGrid1.Rows.Count - 1; i++)
                {
                    PartNo = Convert.ToString(c1FlexGrid1[i + 1, 1]);
                    if ((PartNo).ToUpper() == (TxtPartScode.Text).ToUpper())
                    {
                        c1FlexGrid1.Select(i + 1, 1);
                        count = count + 1;
                        /* GrdflxSuppPrice.SetCellStyle(i + 1, 1, NewStyle2);
                         NewStyle2.BackColor = System.Drawing.Color.Tomato;*/
                        return;
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMrpItems_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String PartNo, Partno1, OrderNo;
                int count = 0;
                for (int i = 0; i < c1FlexGrid1.Rows.Count - 1; i++)
                {
                    PartNo = Convert.ToString(c1FlexGrid1[i + 1, 1]);
                    if ((PartNo).ToUpper() == (TxtPartScode.Text).ToUpper())
                    {
                        c1FlexGrid1.Select(i + 1, 1);
                        count = count + 1;
                        CellStyle cs = c1FlexGrid1.Styles.Add("First");
                        cs.BackColor = Color.Green;
                        c1FlexGrid1.SetCellStyle(i + 1, 1, cs);
                        c1FlexGrid1.SetCellStyle(i + 1, 2, cs);
                        c1FlexGrid1.SetCellStyle(i + 1, 3, cs);
                        c1FlexGrid1.SetCellStyle(i + 1, 4, cs);
                        c1FlexGrid1.SetCellStyle(i + 1, 5, cs);
                        c1FlexGrid1.SetCellStyle(i + 1, 7, cs);
                        //Convert.ToBoolean(c1FlexGridItem[i,5]) == true
                        c1FlexGrid1[i + 1, 6] = true;
                        //NewStyle2.BackColor = System.Drawing.Color.Tomato;
                        //c1FlexGridItem.SetCellStyle(i + 1, 1, NewStyle2);
                        // NewStyle2.BackColor = System.Drawing.Color.Tomato;
                        return;
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TCS_Click(object sender, EventArgs e)
        {

        }

        private void Txtplaceofdispatch_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Place Of Despatch");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                FrmV.ShowDialog(this);
            }
        }

        private void Txtplaceofdispatch_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Place Of Despatch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void Txtplaceofdispatch_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Place Of Despatch");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POSupplierGST");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

      
    }
}